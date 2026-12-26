// What Excel wants of a chart and the schema does not say. A file that breaks one of these opens in
// LibreOffice, and Excel says that it is damaged.
const {SaxesParser} = require('saxes');

// {name, attributes, children, text}
const parse = xml => {
  const parser = new SaxesParser();
  const root = {name: '', attributes: {}, children: [], text: ''};
  const open = [root];
  parser.on('opentag', ({name, attributes}) => {
    const node = {name: name.replace(/^c:/, ''), attributes, children: [], text: ''};
    open[open.length - 1].children.push(node);
    open.push(node);
  });
  parser.on('text', text => {
    open[open.length - 1].text += text;
  });
  parser.on('closetag', () => open.pop());
  parser.on('error', error => {
    throw error;
  });
  parser.write(xml).close();
  return root.children[0];
};

const all = (node, name) => node.children.flatMap(child => (child.name === name ? [child] : []).concat(all(child, name)));
const own = (node, name) => node.children.filter(child => child.name === name);
const value = (node, name) => (own(node, name)[0] || {attributes: {}}).attributes.val;

const AROUND = ['t', 'b', 'l', 'r', 'ctr'];
const PLACES = {
  lineChart: AROUND,
  stockChart: AROUND,
  scatterChart: AROUND,
  bubbleChart: AROUND,
  pieChart: ['bestFit', 'outEnd', 'inEnd', 'ctr'],
  ofPieChart: ['bestFit', 'outEnd', 'inEnd', 'ctr'],
};
const placesOf = group => {
  if (group.name !== 'barChart') return PLACES[group.name] || [];
  return value(group, 'grouping') === 'clustered' ? ['outEnd', 'ctr', 'inEnd', 'inBase'] : ['ctr', 'inEnd', 'inBase'];
};
const AXES = {pieChart: [0], pie3DChart: [0], doughnutChart: [0], ofPieChart: [0], bar3DChart: [2, 3], line3DChart: [3], area3DChart: [2, 3], surfaceChart: [3], surface3DChart: [3]};

// A list of what is wrong
const problemsOf = xml => {
  const problems = [];
  const chart = parse(xml);
  const [area] = all(chart, 'plotArea');
  const groups = area.children.filter(({name}) => /Chart$/.test(name));
  const axes = area.children.filter(({name}) => /Ax$/.test(name));
  const check = (is, text) => is || problems.push(text);

  check(groups.length, 'no group');
  const ids = axes.map(axis => value(axis, 'axId'));
  check(new Set(ids).size === ids.length, 'two axes with one number');
  const used = new Set();
  groups.forEach(group => {
    const own_ = own(group, 'axId').map(({attributes}) => attributes.val);
    check((AXES[group.name] || [2]).includes(own_.length), `${group.name} with ${own_.length} axes`);
    own_.forEach(id => {
      used.add(id);
      check(id === '0' || ids.includes(id), `${group.name} uses the axis ${id}, that is not there`);
    });
    if (!/^(scatter|bubble|pie|doughnut|ofPie)/.test(group.name)) {
      const kinds = own_.slice(0, 2).map(id => (axes.find(axis => value(axis, 'axId') === id) || {}).name);
      check(kinds.includes('valAx') && kinds.some(kind => /^(cat|date)Ax$/.test(kind)), `${group.name} on ${kinds}`);
    }
    all(group, 'dLblPos').forEach(({attributes: {val}}) => check(placesOf(group).includes(val), `${val} in ${group.name}`));
    check(group.name !== 'stockChart' || [3, 4].includes(own(group, 'ser').length), 'a stock chart of other series');
  });
  axes.forEach(axis => {
    const id = value(axis, 'axId');
    check(used.has(id), `nothing uses the axis ${id}`);
    const other = axes.find(one => value(one, 'axId') === value(axis, 'crossAx'));
    check(other, `the axis ${id} crosses one that is not there`);
    check(!other || axis.name === 'serAx' || value(other, 'crossAx') === id, `the axis that ${id} crosses does not cross it`);
    const [min, max] = ['min', 'max'].map(name => value(own(axis, 'scaling')[0], name));
    check(min === undefined || max === undefined || Number(min) < Number(max), `the axis ${id} is from ${min} to ${max}`);
  });
  const series = groups.flatMap(group => own(group, 'ser'));
  ['idx', 'order'].forEach(name => {
    const numbers = series.map(one => value(one, name));
    check(new Set(numbers).size === numbers.length, `two series with one ${name}`);
  });
  ['numCache', 'strCache', 'numLit', 'strLit'].forEach(name =>
    all(chart, name).forEach(cache => {
      const count = Number(value(cache, 'ptCount'));
      const points = own(cache, 'pt').map(({attributes: {idx}}) => Number(idx));
      check(points.every((point, i) => point < count && (!i || point > points[i - 1])), `the places in a ${name}`);
      if (name.startsWith('num')) {
        own(cache, 'pt').forEach(point => {
          const [{text}] = own(point, 'v');
          check(text.startsWith('#') || (text !== '' && Number.isFinite(Number(text))), `the number ${text}`);
        });
      }
    })
  );
  ['dPt', 'dLbl', 'legendEntry'].forEach(name => {
    const parents = [...all(chart, 'ser'), ...all(chart, 'dLbls'), ...all(chart, 'legend')];
    parents.forEach(parent => {
      const places = own(parent, name).map(point => Number(value(point, 'idx')));
      check(places.every((place, i) => !i || place > places[i - 1]), `the order of the ${name}`);
    });
  });
  return problems;
};

module.exports = {parse, all, own, value, problemsOf};
