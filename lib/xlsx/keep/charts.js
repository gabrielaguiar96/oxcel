// What a chart of a file is about: its name, type, title and series. The chart stays as it is in the file,
// and this only reads it. The formulas are those of the file. A name of an element is the one without
// its prefix, for the charts of Excel 2016 have another one and nearly the same elements
const lazy = require('../../utils/lazy')({
  utils: () => require('../../utils/utils'),
  Xml: () => require('./xml'),
});

const EMU_PER_PIXEL = 9525;
// the names that addChart has for them. A type that it does not have is the name of its element
const TYPES = {bar: 'column'};

class Element {
  constructor(text, node) {
    this.text = text;
    this.node = node;
    this.name = node.local;
  }

  static ofText(text) {
    const root = lazy.Xml.rootOf(text);
    return root && new Element(text, root);
  }

  get children() {
    if (!this._children)
      this._children = lazy.Xml.innerOf(this.text, this.node).map(node => new Element(this.text, node));
    return this._children;
  }

  // the first one at the end of a path
  find(...path) {
    return path.reduce((element, name) => element && element.children.find(child => child.name === name), this);
  }

  // all with this name, how deep they may be
  all(name) {
    return this.children.flatMap(child => [...(child.name === name ? [child] : []), ...child.all(name)]);
  }

  get(name) {
    const found = [...this.node.attributes].find(([key]) => lazy.Xml.localOf(key) === name);
    return found && lazy.utils.xmlDecode(found[1]);
  }

  get value() {
    const {text, node} = this;
    return node.isEmpty ? '' : lazy.utils.xmlDecode(text.slice(node.open, node.close));
  }
}

const valueAt = (element, ...path) => {
  const found = element.find(...path);
  return found && found.value;
};

// {formula} for the text of a cell
const readText = tx => {
  const rich = tx && tx.find('rich');
  if (rich) {
    const lines = rich.children.filter(({name}) => name === 'p').map(p =>
      p.children.map(part => (part.name === 'br' ? '\n' : valueAt(part, 't') || '')).join('')
    );
    return lines.join('\n');
  }
  const formula = tx && (valueAt(tx, 'strRef', 'f') || valueAt(tx, 'txData', 'f'));
  if (formula) return {formula};
  return tx && (valueAt(tx, 'v') || valueAt(tx, 'txData', 'v'));
};

const cellsOf = (series, ...names) => {
  const data = series.children.find(({name}) => names.includes(name));
  const [formula] = data ? data.all('f') : [];
  return formula && formula.value;
};

const typeOf = group => {
  const type = group.name.replace(/Chart$/, '');
  const direction = group.find('barDir');
  if (type === 'bar' && direction && direction.get('val') === 'bar') return 'bar';
  return TYPES[type] || type;
};

const readChart = root => {
  const chart = root.find('chart');
  const groups = chart.find('plotArea').children.filter(({name}) => name.endsWith('Chart'));
  const series = groups.flatMap(group =>
    group.children.filter(({name}) => name === 'ser').map(own => ({
      type: typeOf(group),
      name: readText(own.find('tx')),
      categories: cellsOf(own, 'cat', 'xVal'),
      values: cellsOf(own, 'val', 'yVal'),
      sizes: cellsOf(own, 'bubbleSize'),
    }))
  );
  return {type: groups.length ? typeOf(groups[0]) : undefined, title: readText(chart.find('title', 'tx')), series};
};

// waterfall, treemap and the others of Excel 2016
const readChartEx = root => {
  const chart = root.find('chart');
  const data = new Map(root.find('chartData').children.map(own => [own.get('id'), own]));
  const series = chart.all('series').map(own => {
    const id = own.find('dataId');
    const {children: dimensions} = (id && data.get(id.get('val'))) || {children: []};
    const cells = name => {
      const dimension = dimensions.find(child => child.name === name);
      return dimension && valueAt(dimension, 'f');
    };
    return {type: own.get('layoutId'), name: readText(own.find('tx')), categories: cells('strDim'), values: cells('numDim')};
  });
  return {type: series.length ? series[0].type : undefined, title: readText(chart.find('title', 'tx')), series};
};

// what is not there has no key
const clean = object => {
  Object.keys(object).forEach(key => object[key] === undefined && delete object[key]);
  return object;
};

const read = part => {
  try {
    const root = Element.ofText(lazy.Xml.toData(part.data).toString());
    const result = /chartex\+xml$/i.test(part.contentType) ? readChartEx(root) : readChart(root);
    result.series.forEach(clean);
    return result;
  } catch (error) {
    // it is in the file as it was, and nobody knows what it says
    return {type: undefined, title: undefined, series: []};
  }
};

// The frames of an anchor, also those in a group. There are two of a new chart, and the second one says
// that an old program does not have it
const framesOf = element => {
  if (element.name === 'graphicFrame') return [element];
  if (element.name === 'AlternateContent') return element.children.slice(0, 1).flatMap(framesOf);
  return ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor', 'grpSp', 'Choice'].includes(element.name)
    ? element.children.flatMap(framesOf)
    : [];
};

// The charts of a drawing: [{index, name, ext, part}], where `index` is that of its anchor
const chartsOf = ({anchors, rels}) =>
  anchors.flatMap(({xml}, index) => {
    if (!/<(?:[\w-]+:)?graphicFrame\b/.test(xml)) return [];
    const anchor = Element.ofText(xml);
    const size = anchor.name === 'oneCellAnchor' && anchor.find('ext');
    const ext = size ? {width: size.get('cx') / EMU_PER_PIXEL, height: size.get('cy') / EMU_PER_PIXEL} : undefined;
    return framesOf(anchor).flatMap(frame => {
      const chart = frame.find('graphic', 'graphicData', 'chart');
      const {part} = (chart && rels.find(({Id}) => Id === chart.get('id'))) || {};
      return part ? [{index, name: frame.find('nvGraphicFramePr', 'cNvPr').get('name'), ext, part}] : [];
    });
  });

module.exports = {chartsOf, read};
