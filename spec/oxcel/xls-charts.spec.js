// The charts of an .xls are records, and in an .xlsx each one is a file.
//
// XlsxWriter made data/xls/charts.xlsx, and LibreOffice made charts.xls of it. What LibreOffice does
// not write is here as records.
const fs = require('fs');
const path = require('path');
const {deflateRawSync} = require('zlib');
const JSZip = require('jszip');
const X = require('./xls-file');
const C = require('./chart-records');
const {parse, all, own, value, problemsOf} = require('./chart-rules');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, f64, cat, record} = X;
const DATA = path.join(__dirname, 'data/xls');

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const textsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const texts = {};
  await Promise.all(
    Object.keys(zip.files)
      .filter(name => /\.(xml|rels|png)$/.test(name))
      .map(async name => {
        texts[name] = await zip.files[name].async('string');
      })
  );
  return texts;
};
const save = async workbook => textsOf(await workbook.xlsx.writeBuffer());
const warningsOf = workbook => workbook.warnings.map(({feature, worksheet, count}) => [feature, worksheet, count]);

const relsOf = (texts, name) => {
  const rels = texts[name.replace(/([^/]+)$/, '_rels/$1.rels')];
  if (!rels) return [];
  return own(parse(rels), 'Relationship').map(({attributes: {Id, Type, Target}}) => ({
    id: Id,
    type: Type.split('/').pop(),
    name: Target.startsWith('/') ? Target.slice(1) : path.posix.join(path.posix.dirname(name), Target),
  }));
};

// [{sheet, place, xml}] in the order of the sheets and of the places
const chartsOf = texts => {
  const charts = [];
  const rels = relsOf(texts, 'xl/workbook.xml');
  all(parse(texts['xl/workbook.xml']), 'sheet').forEach(({attributes}) => {
    const {name} = rels.find(({id}) => id === attributes['r:id']);
    const drawing = relsOf(texts, name).find(({type}) => type === 'drawing');
    if (!drawing) return;
    const known = relsOf(texts, drawing.name);
    const anchors = parse(texts[drawing.name]).children.filter(anchor => all(anchor, 'chart').length);
    anchors
      .map(anchor => {
        const from = own(anchor, 'xdr:from')[0];
        const corner = tag => (from ? Number(own(from, tag)[0].text) : 0);
        const id = all(anchor, 'chart')[0].attributes['r:id'];
        return {sheet: attributes.name, place: [corner('xdr:row'), corner('xdr:col')], xml: texts[known.find(rel => rel.id === id).name]};
      })
      .sort((a, b) => a.place[0] - b.place[0] || a.place[1] - b.place[1])
      .forEach(chart => charts.push(chart));
  });
  return charts;
};

const wordsOf = node => {
  const [title] = own(node, 'title');
  if (!title) return undefined;
  const [formula] = all(title, 'f');
  return formula ? formula.text : all(title, 'a:t').map(({text}) => text).join('');
};
// what a chart says, without how it looks
const summaryOf = ({sheet, place, xml}) => {
  const root = parse(xml);
  const [area] = all(root, 'plotArea');
  const formula = (node, name) => own(node, name).flatMap(one => all(one, 'f')).map(({text}) => text).join();
  const shown = node => ['showVal', 'showCatName', 'showSerName', 'showPercent'].filter(name => value(node, name) === '1');
  return {
    sheet,
    place,
    title: wordsOf(all(root, 'chart')[0]),
    legend: own(all(root, 'chart')[0], 'legend').map(legend => value(legend, 'legendPos')).join(),
    groups: area.children
      .filter(({name}) => /Chart$/.test(name))
      .map(group => ({
        kind: [group.name, value(group, 'barDir'), value(group, 'grouping'), value(group, 'radarStyle'), value(group, 'overlap'), (value(group, 'gapWidth') || '150') !== '150' && value(group, 'gapWidth')].filter(Boolean).join(' '),
        series: own(group, 'ser')
          .sort((a, b) => value(a, 'order') - value(b, 'order'))
          .map(series => ({
            sources: ['tx', 'cat', 'val', 'xVal', 'yVal'].map(name => formula(series, name)),
            trends: own(series, 'trendline').map(trend => [value(trend, 'trendlineType'), value(trend, 'order'), value(trend, 'forward'), value(trend, 'dispEq') === '1'].join(' ')),
            errors: own(series, 'errBars').map(bars => [value(bars, 'errBarType'), value(bars, 'errValType'), value(bars, 'val')].join(' ')),
            labels: own(series, 'dLbls').map(labels => [...shown(labels), value(labels, 'dLblPos')].join(' ')),
          })),
      })),
    axes: area.children
      .filter(({name}) => /Ax$/.test(name))
      .map(axis => {
        const [scaling] = own(axis, 'scaling');
        return [axis.name, wordsOf(axis), ...['logBase', 'orientation', 'min', 'max'].map(name => value(scaling, name)), value(axis, 'crosses'), value(axis, 'crossesAt')].join(' ');
      })
      .sort(),
  };
};

(engine && engine.name === 'rust' ? describe : describe.skip)('oxcel: the charts of an .xls', () => {
  describe('of a file that LibreOffice made', () => {
    let original;
    let workbook;
    let saved;
    before(async () => {
      original = await textsOf(fs.readFileSync(path.join(DATA, 'charts.xlsx')));
      workbook = await load(fs.readFileSync(path.join(DATA, 'charts.xls')));
      saved = await save(workbook);
    });

    it('are all there, and nothing is lost', () => {
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(chartsOf(saved)).to.have.length(31);
    });

    it('say the same as those of the .xlsx', () => {
      const [ours, theirs] = [saved, original].map(texts => chartsOf(texts).map(summaryOf));
      const at = name => theirs.find(({title}) => title === name);
      // What LibreOffice changed: it is so in the .xls. It draws these from the last one to the first
      ['area None', 'radar filled'].forEach(name => at(name).groups[0].series.reverse());
      // the title that Excel makes of the only series, and one that was in a cell
      [20, 29].forEach(i => Object.assign(theirs[i], {title: 'North & "South"'}));
      Object.assign(theirs[26], {title: 'North & "South"'});
      Object.assign(theirs[27], {title: 'Own'});
      Object.assign(theirs[30], {title: 'East'});
      theirs[27].groups[0].series[0].labels = ['showVal showCatName '];
      // an axis that may have dates, but has none
      theirs[22].axes[0] = theirs[22].axes[0].replace('dateAx', 'catAx');
      // the line on the other axis has the names of the first one
      at('Two axes').groups[1].series[0].sources[1] = '';
      ours.forEach((chart, i) => expect(chart).to.deep.equal(theirs[i]));
    });

    it('follow the rules of Excel, as the original does', () => {
      [original, saved].forEach(texts =>
        chartsOf(texts).forEach(({title, xml}) => expect(problemsOf(xml), title).to.deep.equal([]))
      );
    });

    it('have the colors, lines and fonts', () => {
      const [ours, theirs] = [saved, original].map(texts => parse(chartsOf(texts)[23].xml));
      const looks = (root, tag) => {
        const [spPr] = own(own(all(root, tag)[0], 'ser')[0], 'spPr');
        const colorOf = node => own(node, 'a:solidFill').map(fill => fill.children[0].attributes.val);
        return [colorOf(spPr), colorOf(own(spPr, 'a:ln')[0])];
      };
      expect(looks(ours, 'barChart')).to.deep.equal(looks(theirs, 'barChart'));
      expect(looks(ours, 'lineChart')).to.deep.equal(looks(theirs, 'lineChart'));
      const [font, original_] = [ours, theirs].map(root => all(own(all(root, 'chart')[0], 'title')[0], 'a:rPr')[0]);
      const latin = node => own(node, 'a:latin')[0].attributes.typeface;
      expect([font.attributes.sz, font.attributes.i, latin(font)]).to.deep.equal([original_.attributes.sz, '1', latin(original_)]);
      expect(all(font, 'a:srgbClr')[0].attributes.val).to.equal('123456');
    });

    it('are with the picture and the comment of their sheet', () => {
      const sheet = workbook.getWorksheet('Mixed');
      expect(sheet.getImages()).to.have.length(1);
      expect(sheet.getCell('A1').note.texts.map(({text}) => text).join('')).to.contain('A note');
      const {name} = relsOf(saved, 'xl/worksheets/sheet6.xml').find(({type}) => type === 'drawing');
      const rels = relsOf(saved, name);
      expect(rels.map(({type}) => type).sort()).to.deep.equal(['chart', 'chart', 'image']);
      expect(new Set(rels.map(({id}) => id)).size).to.equal(3);
      const ids = all(parse(saved[name]), 'xdr:cNvPr').map(({attributes: {id}}) => id);
      expect(new Set(ids).size).to.equal(3);
      expect(relsOf(saved, 'xl/worksheets/sheet6.xml').map(({type}) => type)).to.include('comments');
    });

    it('follow a sheet with a new name, and know when it is gone', async () => {
      const namesOf = texts => [...new Set(chartsOf(texts).flatMap(({xml}) => all(parse(xml), 'f')).map(({text}) => text.replace(/\$.*/, '')))];
      const own_ = await load(fs.readFileSync(path.join(DATA, 'charts.xls')));
      own_.getWorksheet('Data').name = 'New one';
      expect(namesOf(await save(own_))).to.deep.equal(['\'New one\'!']);
      own_.removeWorksheet('New one');
      expect(namesOf(await save(own_))).to.deep.equal(['#REF!']);
    });

    it('follow their cells when a row comes before them, and are in a copy of their sheet', async () => {
      const own_ = await load(fs.readFileSync(path.join(DATA, 'charts.xls')));
      const [before] = chartsOf(await save(own_));
      const formulas = ({xml}) => all(parse(xml), 'f').map(({text}) => text);
      const down = text => text.replace(/\$(\d+)/g, (_all, row) => `$${Number(row) + 1}`);
      own_.getWorksheet('Data').insertRow(1, ['x']);
      // the sheet has only charts, and nothing moves if no cell is pushed
      own_.getWorksheet('Kinds').getCell('A1').value = 'title';
      own_.getWorksheet('Kinds').insertRow(1, ['x']);
      const copy = own_.addWorksheet('Copy');
      copy.model = {...own_.getWorksheet('Kinds').model, name: 'Copy', id: copy.id};
      const charts = chartsOf(await save(own_));
      const [after] = charts;
      expect(before.sheet).to.equal('Kinds');
      expect(formulas(after)).to.deep.equal(formulas(before).map(down));
      // LibreOffice says in this file that its charts do not move with the cells
      expect(after.place).to.deep.equal(before.place);
      const [kinds, copies] = ['Kinds', 'Copy'].map(name => charts.filter(({sheet}) => sheet === name));
      expect(copies).to.have.length(kinds.length);
      expect(formulas(copies[0])).to.deep.equal(formulas(after));
    });

    it('are there after the .xlsx is read and saved once more', async () => {
      const again = await save(await load(await workbook.xlsx.writeBuffer()));
      const [ours, first] = [again, saved].map(texts => chartsOf(texts).map(summaryOf));
      expect(ours).to.deep.equal(first);
    });

    it('go away with their sheet, and with ignoreNodes', async () => {
      const own_ = await load(fs.readFileSync(path.join(DATA, 'charts.xls')));
      own_.removeWorksheet('Kinds');
      expect(chartsOf(await save(own_))).to.have.length(16);
      const without = new ExcelJS.Workbook();
      await without.xlsx.load(fs.readFileSync(path.join(DATA, 'charts.xls')), {ignoreNodes: ['drawing']});
      expect(warningsOf(without)).to.deep.equal([]);
      expect(chartsOf(await save(without)).map(({sheet}) => sheet)).to.deep.equal([]);
    });
  });

  // [the workbook, what is in the first chart of it]
  const cells = [0, 1, 2, 3].flatMap(row => [X.label(row, 0, `r${row}`), X.number(row, 1, row * 10), X.number(row, 2, 5), X.number(row, 3, row)]);
  const globals = [X.font('Arial'), X.xf(), ...C.LINKS];
  const fileOf = (records, more = {}) => X.file([...cells, ...records], {globals, ...more});
  const read = async (records, more) => {
    const workbook = await load(fileOf(records, more));
    const texts = await save(workbook);
    const charts = chartsOf(texts);
    charts.forEach(({xml}) => expect(problemsOf(xml)).to.deep.equal([]));
    return {workbook, texts, charts, roots: charts.map(({xml}) => parse(xml))};
  };
  const readChart = async (options, more) => {
    const {roots, ...rest} = await read([X.drawing([C.shape(C.chart(options))])], more);
    expect(roots).to.have.length(1);
    return {root: roots[0], ...rest};
  };
  const attribute = (root, name) => all(root, name).map(({attributes: {val}}) => val);
  const BAR = C.group(0x1017, u16(0, 150, 0));
  const LINE = C.group(0x1018, u16(0));
  const view = (flags, turn = 20, up = 15) => record(0x103a, u16(turn, up, 30, 100, 100, 150, flags));

  describe('of records that LibreOffice does not write', () => {
    const three = [0, 1, 2].map(place => C.series(place));
    const kinds = {
      bar3DChart: {groups: [C.group(0x1017, u16(0, 150, 0), view(0x16))]},
      line3DChart: {groups: [C.group(0x1018, u16(0), view(0x15))], axes: [C.categories(), C.values(), C.depth()]},
      area3DChart: {groups: [C.group(0x101a, u16(1), view(0x15))]},
      pie3DChart: {groups: [C.group(0x1019, u16(90, 0, 0), view(0x15))], axes: []},
      doughnutChart: {groups: [C.group(0x1019, u16(0, 60, 0))], axes: []},
      ofPieChart: {groups: [C.group(0x1061, cat(u8(2, 0), u16(3, 0, 0, 0, 75, 100), f64(0), u16(0)), record(0x1067, u16(4), u8(0b0110)))], axes: []},
      bubbleChart: {groups: [C.group(0x101b, u16(80, 1, 1))], axes: [C.values(), C.values()], list: [C.series(0, {bubbles: true})]},
      surfaceChart: {groups: [C.group(0x103f, u16(1), view(0x4, 0, 90))], axes: [C.categories(), C.values(), C.depth()], list: three},
      surface3DChart: {groups: [C.group(0x103f, u16(0), view(0x5))], axes: [C.categories(), C.values(), C.depth()], list: three},
    };
    Object.entries(kinds).forEach(([name, options]) =>
      it(`a ${name}`, async () => {
        const {root, workbook} = await readChart(options);
        expect(warningsOf(workbook)).to.deep.equal([]);
        expect(all(root, 'plotArea')[0].children.filter(({name: tag}) => /Chart$/.test(tag)).map(({name: tag}) => tag)).to.deep.equal([name]);
        expect(all(root, 'ser')).to.have.length((options.list || [1]).length);
      })
    );

    it('and what each of them has of its own', async () => {
      const of = async name => (await readChart(kinds[name])).root;
      expect(attribute(await of('doughnutChart'), 'holeSize')).to.deep.equal(['60']);
      expect(attribute(await of('pie3DChart'), 'rotY')).to.deep.equal(['90']);
      expect(attribute(await of('surface3DChart'), 'wireframe')).to.deep.equal(['1']);
      const pie = await of('ofPieChart');
      expect([attribute(pie, 'ofPieType'), attribute(pie, 'splitType')]).to.deep.equal([['bar'], ['cust']]);
      expect(all(all(pie, 'custSplit')[0], 'secondPiePt')).to.have.length(2);
      const bubbles = await of('bubbleChart');
      expect(attribute(bubbles, 'bubbleScale')).to.deep.equal(['80']);
      expect(all(all(bubbles, 'bubbleSize')[0], 'f')[0].text).to.equal('Sheet1!$D$2:$D$4');
    });

    it('columns with points or with a pie', async () => {
      const list = [C.series(0), C.series(1, {group: 1})];
      const points = await readChart({list, groups: [BAR, C.group(0x101b, u16(100, 1, 0))]});
      expect([attribute(points.root, 'idx'), all(points.root, 'valAx').length, all(points.root, 'catAx').length]).to.deep.equal([['0', '1'], 1, 1]);
      const pie = await readChart({list, groups: [BAR, C.group(0x1019, u16(0, 0, 0))]});
      expect([all(pie.root, 'barChart'), all(pie.root, 'pieChart')].map(({length}) => length)).to.deep.equal([1, 1]);
    });

    it('a picture in the columns, another one in each chart', async () => {
      const png = seed => cat(Buffer.from('89504e470d0a1a0a', 'hex'), Buffer.alloc(60, seed));
      const filled = data => {
        const blip = X.art(0xf01e, 0x6e0, 0, Buffer.alloc(16), u8(255), data);
        const store = X.art(0xf007, 6, 2, u8(6, 6), Buffer.alloc(16), u16(255), u32(blip.length, 1, 0), u8(0, 0, 0, 0), blip);
        const picture = cat(u16(0x186 | 0x4000 | 0x8000), u32(store.length), store); // eslint-disable-line no-bitwise
        return record(0x1066, X.art(0xf00b, 2, 3, u16(0x180), u32(3), picture.subarray(0, 6), store), X.art(0xf122, 0, 3));
      };
      const looks = data => [record(0x1007, u32(0), u16(0, 0, 1, 0)), record(0x100a, u32(0, 0), u16(1, 0, 8, 9)), filled(data)];
      const shapes = [1, 2].map(seed => C.shape(C.chart({groups: [BAR], list: [C.series(0, {looks: looks(png(seed))})]}), {id: seed}));
      const workbook = await load(fileOf([X.drawing(shapes)]));
      const bytes = await workbook.xlsx.writeBuffer();
      const texts = await textsOf(bytes);
      const zip = await JSZip.loadAsync(bytes);
      const found = [1, 2].map(i => {
        const [{attributes}] = all(parse(texts[`xl/charts/chart${i}.xml`]), 'a:blip');
        const {type, name} = relsOf(texts, `xl/charts/chart${i}.xml`).find(({id}) => id === attributes['r:embed']);
        expect(type).to.equal('image');
        return name;
      });
      expect(new Set(found).size).to.equal(2);
      const pictures = await Promise.all(found.map(name => zip.file(name).async('nodebuffer')));
      pictures.forEach((data, i) => expect(data.equals(png(i + 1))).to.equal(true));
      expect(texts['[Content_Types].xml']).to.contain('image/png');
      expect(warningsOf(workbook)).to.deep.equal([]);
    });

    it('a gradient, with a warning if an .xlsx does not have its kind', async () => {
      const columns = kind => {
        const gradient = record(0x1066, X.art(0xf00b, 3, 3, u16(0x180), u32(kind), u16(0x181), u32(0xff), u16(0x183), u32(0xff00)), X.art(0xf122, 0, 3));
        const looks = [record(0x1007, u32(0), u16(0, 0, 1, 0)), record(0x100a, u32(0, 0), u16(1, 0, 8, 9)), gradient];
        return readChart({groups: [BAR], list: [C.series(0, {looks})]});
      };
      for (const [kind, isSame] of [[5, true], [6, false], [7, true], [8, false]]) {
        const {root, workbook} = await columns(kind);
        expect(all(root, 'a:gradFill')).to.have.length(kind < 8 ? 1 : 0);
        expect(warningsOf(workbook)).to.deep.equal(isSame ? [] : [['chartLooks', 'Sheet1', 1]]);
      }
    });

    it('axes without their labels, as Excel shows them', async () => {
      const place = record(0x101e, u8(0, 0, 3, 1), Buffer.alloc(26));
      // the kind of the line, and the bit that keeps the labels
      const line = (kind, bit) => [place, record(0x1021, u16(0)), record(0x1007, u32(0), u16(kind, 0, bit * 4, 0))];
      const second = (...axis) =>
        C.box(0x1041, cat(u16(1), C.nothing(16)), C.position(400, 400, 3200, 3200), C.categories(...axis), C.values(), C.group(0x1018, u16(0)));
      const labels = async (first, values, extra) => {
        const {root} = await readChart({
          list: [C.series(0), C.series(1, {group: 1})],
          groups: [BAR],
          axes: [C.categories(...first), C.values({}, ...values)],
          more: [second(...extra)],
        });
        expect(all(root, 'delete').map(({attributes: {val}}) => val)).to.deep.equal(['0', '0', '0', '0']);
        return attribute(root, 'tickLblPos');
      };
      expect(await labels(line(0, 1), line(5, 1), line(0, 1))).to.deep.equal(['nextTo', 'nextTo', 'nextTo', 'nextTo']);
      expect(await labels(line(0, 0), line(0, 0), line(0, 0))).to.deep.equal(['nextTo', 'nextTo', 'none', 'nextTo']);
      expect(await labels(line(5, 0), line(5, 0), line(5, 0))).to.deep.equal(['none', 'none', 'none', 'nextTo']);
    });

    it('prices with a line from the highest to the lowest', async () => {
      const none = record(0x1007, u32(0), u16(5, 0xffff, 0, 0x4d));
      const range = [record(0x101c, u16(1)), record(0x1007, u32(0xff), u16(0, 0, 0, 10))];
      const list = [0, 1, 2].map(place => C.series(place, {looks: [none]}));
      const prices = await readChart({list, groups: [C.group(0x1018, u16(0), ...range)]});
      expect(all(prices.root, 'stockChart')).to.have.length(1);
      expect(all(all(prices.root, 'hiLowLines')[0], 'a:srgbClr')[0].attributes.val).to.equal('FF0000');
      // lines that are to be seen are a chart of lines
      const lines = await readChart({list: three, groups: [C.group(0x1018, u16(0), ...range)]});
      expect(all(lines.root, 'lineChart')).to.have.length(1);
      expect(all(lines.root, 'hiLowLines')).to.have.length(1);
    });

    it('a chart with a name and a text for the blind, that is hidden', async () => {
      const words = text => Buffer.from(`${text}\0`, 'utf16le');
      const props = [[896, words('Sales')], [897, words('What it shows')], [959, 0x20002]];
      const {texts} = await read([X.drawing([C.shape(C.chart({groups: [BAR]}), {props})])]);
      const [{attributes}] = all(parse(texts['xl/drawings/drawing1.xml']), 'xdr:cNvPr');
      expect(attributes).to.include({name: 'Sales', descr: 'What it shows', hidden: '1'});
    });

    it('a sheet that is only a chart', async () => {
      const caches = [record(0x1065, u16(1)), ...[7, 8, 9].map((number, i) => X.number(i, 0, number)), record(0x1065, u16(2)), X.label(0, 0, 'a'), X.label(2, 0, 'c')];
      const big = [
        record(0x14, X.text16('&CTop')),
        record(0x26, f64(0.25)),
        record(0xa1, u16(9, 100, 1, 1, 1, 0, 600, 600), f64(0.3), f64(0.3), u16(1)),
        record(0x12, u16(1)),
        ...C.chart({groups: [BAR], after: caches}),
        record(0xa0, u16(3, 4)),
        record(0x862, u16(0x862, 0), Buffer.alloc(8), u32(20, 10)),
      ];
      const sheets = [
        {name: 'Cells', records: cells},
        {name: 'Big', kind: 2, bof: 0x20, records: big},
        {name: 'Last', records: [X.drawing([C.shape(C.chart({groups: [LINE]}))])]},
      ];
      const workbook = await load(X.container({Workbook: X.stream({globals, sheets})}));
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(['Cells', 'Last']);
      const texts = await save(workbook);
      const charts = chartsOf(texts);
      expect(charts.map(({sheet}) => sheet)).to.deep.equal(['Big', 'Last']);
      expect(all(parse(texts['xl/workbook.xml']), 'sheet').map(({attributes: {name}}) => name)).to.deep.equal(['Cells', 'Big', 'Last']);
      const root = parse(charts[0].xml);
      expect(all(all(root, 'val')[0], 'v').map(({text}) => text)).to.deep.equal(['7', '8', '9']);
      expect(all(all(root, 'cat')[0], 'v').map(({text}) => text)).to.deep.equal(['a', 'c']);
      const sheet = parse(texts['xl/chartsheets/sheet1.xml']);
      expect(all(sheet, 'pageMargins')[0].attributes.left).to.equal('0.25');
      expect(all(sheet, 'pageSetup')[0].attributes).to.include({paperSize: '9', orientation: 'landscape'});
      expect(all(sheet, 'oddHeader')[0].text).to.equal('&CTop');
      expect(all(sheet, 'sheetProtection')[0].attributes.content).to.equal('1');
      expect(all(sheet, 'sheetView')[0].attributes.zoomScale).to.equal('75');
      // and once more
      const again = await save(await load(await workbook.xlsx.writeBuffer()));
      expect(chartsOf(again).map(summaryOf)).to.deep.equal(charts.map(summaryOf));
    });

    it('the page of a chart in a sheet, for when it is printed alone', async () => {
      const setup = (paper, flags) => record(0xa1, u16(paper, 100, 7, 1, 1, flags, 600, 600), f64(0.6), f64(0.2), u16(2));
      const settingsOf = async (...page) => {
        const {texts, workbook} = await read([X.drawing([C.shape([...page, ...C.chart({groups: [BAR]})])])]);
        const again = await save(await load(await workbook.xlsx.writeBuffer()));
        const [found] = all(parse(chartsOf(texts)[0].xml), 'printSettings');
        expect(all(parse(chartsOf(again)[0].xml), 'printSettings')).to.deep.equal(found ? [found] : []);
        return {found, warnings: warningsOf(workbook)};
      };
      const {found, warnings} = await settingsOf(
        record(0x14, X.text16('&CTop & more')),
        record(0x15, X.text16('&RPage &P')),
        record(0x26, f64(1.25)),
        record(0x28, f64(1.5)),
        setup(9, 8 | 16 | 128),
        record(0x33, u16(3))
      );
      expect(warnings).to.deep.equal([]);
      expect(found.children.map(({name}) => name)).to.deep.equal(['headerFooter', 'pageMargins', 'pageSetup']);
      expect(all(found, 'oddHeader')[0].text).to.equal('&CTop & more');
      expect(all(found, 'oddFooter')[0].text).to.equal('&RPage &P');
      // what the file does not say is as in Excel 2003
      expect(all(found, 'pageMargins')[0].attributes).to.deep.equal({l: '1.25', r: '0.75', t: '1.5', b: '1', header: '0.6', footer: '0.2'});
      expect(all(found, 'pageSetup')[0].attributes).to.deep.equal({
        paperSize: '9', firstPageNumber: '7', orientation: 'landscape', blackAndWhite: '1', draft: '1', useFirstPageNumber: '1', copies: '2',
      });
      // without the data of a printer the paper means nothing
      const plain = await settingsOf(setup(9, 4));
      expect(all(plain.found, 'pageSetup')[0].attributes).to.deep.equal({orientation: 'portrait'});
      expect((await settingsOf()).found).to.equal(undefined);
      // a picture in the header
      expect((await settingsOf(record(0x866, Buffer.alloc(30)))).warnings.map(([feature]) => feature)).to.deep.equal(['headerImages']);
    });

    it('how big a sheet that is only a chart is on the paper has a warning', async () => {
      const warningsWith = async (...size) => {
        const big = {name: 'Big', kind: 2, bof: 0x20, records: [...size, ...C.chart({groups: [BAR]})]};
        return warningsOf(await load(X.container({Workbook: X.stream({globals, sheets: [{name: 'Cells', records: cells}, big]})})));
      };
      const size = code => record(0x33, u16(code));
      expect(await warningsWith()).to.deep.equal([]);
      for (const code of [0, 1]) expect(await warningsWith(size(code))).to.deep.equal([]); // eslint-disable-line no-await-in-loop
      for (const code of [2, 3]) expect(await warningsWith(size(code))).to.deep.equal([['chartSizes', 'Big', 1]]); // eslint-disable-line no-await-in-loop
    });

    it('a chart of Excel 5.0', async () => {
      const anchor = [1, 512, 2, 128, 5, 0, 12, 0];
      const object = record(0x5d, u32(1), u16(5, 7, 0x614, ...anchor, 0), Buffer.alloc(8));
      const list = [
        C.box(
          0x1003,
          u16(1, 1, 3, 3),
          C.link(0),
          record(0x100d, u16(0), u8(5), Buffer.from('Sales')),
          C.link(1),
          C.link(2),
          C.format(0xffff, 0, record(0x1007, u32(0x0000ff), u16(0, 1, 0)), record(0x100a, u32(0x00ff00, 0), u16(1, 0))),
          record(0x1045, u16(0))
        ),
      ];
      const caches = [record(0x1065, u16(1)), ...[4, 5, 6].map((value_, i) => X.number(i, 0, value_)), record(0x1065, u16(2)), record(0x204, u16(0, 0, 0), u16(1), u8(97))];
      const xf = record(0xe0, u16(0, 0, 1, 0x20), Buffer.alloc(8));
      const font = record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0), u8(5), Buffer.from('Arial'));
      const records = [object, X.BOF(0x20, 0x500), ...C.chart({list, groups: [BAR], after: caches}), X.EOF];
      const workbook = await load(X.container({Book: X.stream({version: 0x500, globals: [font, xf], sheets: [{name: 'Old', records}]})}));
      expect(warningsOf(workbook)).to.deep.equal([]);
      const [{xml, place}] = chartsOf(await save(workbook));
      expect(place).to.deep.equal([2, 1]);
      expect(problemsOf(xml)).to.deep.equal([]);
      const root = parse(xml);
      expect(all(all(root, 'tx')[0], 'v')[0].text).to.equal('Sales');
      expect(all(all(root, 'val')[0], 'v').map(({text}) => text)).to.deep.equal(['4', '5', '6']);
      expect(all(all(root, 'ser')[0], 'a:srgbClr').map(({attributes: {val}}) => val)).to.deep.equal(['00FF00', 'FF0000']);
    });
  });

  describe('with what Excel 2007 adds', () => {
    it('another base of a logarithm, and other steps', async () => {
      const {root} = await readChart({
        groups: [BAR],
        axes: [
          C.categories(C.added(4, [2, 0x2e, 1], [4, 0x51, 3], [4, 0x52, 2])),
          C.values({min: 1, max: 3, flags: 0x13c}, C.added(1, [3, 0x55, 1024], [3, 0x56, 4], [3, 0x00, 2])),
        ],
      });
      const [scaling] = all(all(root, 'valAx')[0], 'scaling');
      expect(['logBase', 'max', 'min'].map(name => value(scaling, name))).to.deep.equal(['2', '1024', '4']);
      const [axis] = all(root, 'catAx');
      expect(['tickLblSkip', 'tickMarkSkip', 'noMultiLvlLbl'].map(name => value(axis, name))).to.deep.equal(['3', '2', '1']);
    });

    it('the style, the walls, the turns and the blank cells', async () => {
      const {root, workbook} = await readChart({
        groups: [C.group(0x1017, u16(0, 150, 0), view(0x13))],
        axes: [C.categories(record(0x1021, u16(3)), record(0x1007, u32(0), u16(0, 0, 1, 0))), C.values({}, record(0x1021, u16(3)), record(0x1007, u32(0), u16(0, 0, 1, 0)))],
        more: [
          C.text(1, 'Over', {more: [C.added(0x19, [2, 0x2f, 1])]}),
          C.added(5, [2, 0x5b, 0], [0, 0x59], [4, 0x35, 99], [1, 0x59], [4, 0x35, 7], [4, 0x36, 8], [6, 0x66, 0x69]),
          C.added(0x16, [4, 0x4d, 60], [4, 0x4e, -30], [4, 0x4f, 200]),
        ],
        after: [C.added(2, [4, 0x03, 34])],
      });
      // the side wall has another one
      expect(warningsOf(workbook)).to.deep.equal([['chartParts', 'Sheet1', 1]]);
      expect(value(root, 'style')).to.equal('34');
      const [chart] = all(root, 'chart');
      expect(['dispBlanksAs', 'showDLblsOverMax'].map(name => value(chart, name))).to.deep.equal(['span', '0']);
      expect(value(own(chart, 'title')[0], 'overlay')).to.equal('1');
      expect(['rotX', 'rotY', 'perspective'].map(name => value(own(chart, 'view3D')[0], name))).to.deep.equal(['-30', '200', '60']);
      expect(['floor', 'sideWall', 'backWall'].map(name => value(own(chart, name)[0], 'thickness'))).to.deep.equal(['8', '0', '7']);
    });

    // of a file that Excel wrote: any_sheets.xls of calamine, that has the MIT license
    const line = Buffer.from('c0c0c0000000ffff00001600', 'hex');
    const fill = Buffer.from('ffffff00000000000100000009004d00', 'hex');
    const SUM = 0x8c0ddd89;
    const xml = '<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:spPr>';
    const frame = (text, sum = SUM, own_ = line) =>
      C.box(0x1032, u16(0, 2), record(0x1007, own_), record(0x100a, fill), record(0x8a4, u16(0x8a4, 0), Buffer.alloc(8), u32(0, sum, Buffer.byteLength(text)), Buffer.from(text)));
    const looksOf = async (...args) => {
      const {root, texts} = await readChart({groups: [BAR], more: [frame(...args)]});
      const [spPr] = own(root, 'spPr');
      return {spPr, all: Object.values(texts).join('')};
    };

    it('the XML of a color, if the old record is still the same', async () => {
      const same = await looksOf(xml);
      expect(all(same.spPr, 'a:schemeClr')[0].attributes.val).to.equal('bg1');
      // another program changed the line
      const other = Buffer.from(line);
      other[0] = 1;
      const changed = await looksOf(xml, SUM, other);
      expect(all(changed.spPr, 'a:schemeClr')).to.have.length(0);
      expect(all(changed.spPr, 'a:srgbClr').map(({attributes: {val}}) => val)).to.deep.equal(['FFFFFF', '01C0C0']);
    });

    it('but no XML that is something else', async () => {
      const wrap = inside => xml.replace('<a:solidFill>', `${inside}<a:solidFill>`);
      const bad = [
        wrap('<a:blipFill><a:blip r:embed="rId1" xmlns:r="urn:x"/></a:blipFill>'),
        wrap('<b:evil xmlns:b="urn:evil"/>'),
        xml.replace('<a:spPr', '<!DOCTYPE a [<!ENTITY evil "evil">]><a:spPr').replace('bg1', '&evil;'),
        xml.replace('main"', 'evil"'),
        xml.slice(0, -9),
        wrap(`${'<a:evil>'.repeat(200)}${'</a:evil>'.repeat(200)}`),
      ];
      for (const text of bad) {
        const {spPr, all: everything} = await looksOf(text); // eslint-disable-line no-await-in-loop
        expect(all(spPr, 'a:srgbClr'), text.slice(0, 200)).to.have.length(2);
        expect(everything).not.to.contain('evil');
      }
    });
  });

  describe('that are not all known', () => {
    const LABEL = {one: 0, two: 1, flags: 4};

    it('have their places as parts of all the chart, though the file does not count its border', async () => {
      const legend = C.box(0x1015, cat(C.nothing(16), u8(3, 1), u16(0)), record(0x104f, u16(5, 1), u32(2000, 1000, 100, 60)));
      const options = {groups: [C.group(0x1017, u16(0, 150, 0), legend)], flags: 0x12};
      const placesOf = root =>
        ['plotArea', 'legend'].map(name => {
          const [layout] = all(all(root, name)[0], 'manualLayout');
          return ['x', 'y', 'w', 'h'].map(side => Number(attribute(layout, side)[0]).toFixed(4));
        });
      // 4 points of 400 and of 300, at each side
      const {root} = await readChart(options);
      expect(placesOf(root)).to.deep.equal([['0.1080', '0.1107', '0.7840', '0.7787'], ['0.5000', '0.2567', '0.2500', '0.2000']]);
      // a sheet that is a chart has no border
      const book = X.stream({globals, sheets: [{name: 'Cells', records: cells}, {name: 'Chart', kind: 2, bof: 0x20, records: C.chart(options)}]});
      const [sheet] = chartsOf(await save(await load(X.container({Workbook: book}))));
      expect(placesOf(parse(sheet.xml))).to.deep.equal([['0.1000', '0.1000', '0.8000', '0.8000'], ['0.5000', '0.2500', '0.2500', '0.2000']]);
    });

    it('have the place of a label that the user moved', async () => {
      const layoutOf = root => ['x', 'y'].map(name => Number(attribute(all(root, 'dLbl')[0], name)[0]).toFixed(2));
      const columns = await readChart({groups: [BAR], more: [C.text(4, null, {...LABEL, place: [100, -200]})]});
      expect(layoutOf(columns.root)).to.deep.equal(['0.08', '-0.16']);
      expect(warningsOf(columns.workbook)).to.deep.equal([]);
      // three equal slices: the second one is at the bottom, and goes to the left
      const caches = [record(0x1065, u16(1)), ...[1, 1, 1].map((value_, i) => X.number(i, 0, value_))];
      const pie = await readChart({groups: [C.group(0x1019, u16(0, 0, 0))], axes: [], more: [C.text(4, null, {...LABEL, place: [90, 0]})], after: caches, size: [300, 300]});
      expect(layoutOf(pie.root)).to.deep.equal(['-0.43', '-0.43']);
      // it depends on where Excel puts the others
      expect(warningsOf(pie.workbook)).to.deep.equal([['chartLooks', 'Sheet1', 1]]);
      const others = [
        // the categories go up, and the values to the right: a chart of Excel 2010 has both places
        {groups: [C.group(0x1017, u16(0, 150, 1))], place: [100, 0], layout: ['0.00', '-0.08']},
        // but how far one goes to the side is not sure
        {groups: [C.group(0x1017, u16(0, 150, 1))], layout: ['0.16', '-0.08'], warning: 'chartParts'},
        // axes that go the other way
        {groups: [BAR], axes: [C.box(0x101d, Buffer.alloc(18), record(0x1020, u16(1, 1, 1, 5))), C.values({flags: 0x15f})], layout: ['-0.08', '0.16']},
        // a label is in the middle of a ring
        {groups: [C.group(0x1019, u16(0, 50, 0))], axes: [], place: [90, 0], after: caches, size: [300, 300], layout: ['-0.29', '-0.29'], warning: 'chartLooks'},
        {groups: [C.group(0x103e, u16(1, 0))], size: [600, 300], layout: ['0.02', '-0.08']},
      ];
      for (const {layout, warning, place = [100, -200], ...chart} of others) {
        // eslint-disable-next-line no-await-in-loop
        const {root, workbook} = await readChart({...chart, more: [C.text(4, null, {...LABEL, place})]});
        expect(layoutOf(root)).to.deep.equal(layout);
        expect(warningsOf(workbook)).to.deep.equal(warning ? [[warning, 'Sheet1', 1]] : []);
      }
    });

    it('are read, with a warning for what is not', async () => {
      // the angle of a slice in the second pie is not known
      const second = C.group(0x1061, cat(u8(2, 0), u16(3, 0, 0, 0, 75, 100), f64(0), u16(0)));
      const label = C.text(4, null, {...LABEL, place: [100, 0]});
      const theme = C.added(2, [7, 0x33, Buffer.from('theme')]);
      const {workbook} = await readChart({groups: [second], axes: [], more: [label], after: [theme]});
      expect(warningsOf(workbook)).to.deep.equal([['chartParts', 'Sheet1', 2]]);
      expect(workbook.warnings[0].message).to.contain('theme');
      const looks = await readChart({groups: [BAR], more: [C.added(5, [7, 0x1e, Buffer.from('look')], [2, 0x5b, 1], [0, 0x59], [4, 0x35, 9], [1, 0x59])]});
      expect(warningsOf(looks.workbook)).to.deep.equal([['chartParts', 'Sheet1', 2]]);
      const formula = C.box(0x1003, u16(1, 1, 3, 3, 1, 0), C.link(0), C.link(1, u8(0x7f, 0x7f)), C.link(2), C.link(3), record(0x1045, u16(0)));
      const strange = await readChart({groups: [BAR], list: [C.series(0), formula]});
      expect(warningsOf(strange.workbook)).to.deep.equal([['chartParts', 'Sheet1', 1]]);
      const drawn = await readChart({groups: [BAR], after: [X.object(2, 1)]});
      expect(warningsOf(drawn.workbook)).to.deep.equal([['shapes', 'Sheet1', 1]]);
    });

    describe('a theme of its own', () => {
      const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
      const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
      const colors = `<a:clrScheme xmlns:a="${DRAWING}" name="x"/>`;
      const themeOf = inside => `<a:themeOverride xmlns:a="${DRAWING}" xmlns:r="${OFFICE}">${inside}</a:themeOverride>`;
      const MAP = 'bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent2" accent2="accent1" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
      const mapOf = inside => Buffer.from(`<a:clrMapOvr xmlns:a="${DRAWING}">${inside}</a:clrMapOvr>`);
      const pack = (xml, change = () => {}) => {
        const zip = new JSZip();
        zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>');
        zip.file('theme/theme/themeOverride1.xml', xml);
        change(zip);
        return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
      };
      const readWith = (...added) => readChart({groups: [BAR], after: [C.added(2, ...added)]});
      // [the theme of the only chart, its rels]
      const themeIn = ({texts}) => {
        const [found] = relsOf(texts, 'xl/charts/chart1.xml').filter(({type}) => type === 'themeOverride');
        return found && [texts[found.name], relsOf(texts, found.name)];
      };

      it('is a part, with its pictures', async () => {
        const picture = '<a:fmtScheme><a:blipFill><a:blip r:embed="rId1"/></a:blipFill></a:fmtScheme>';
        const withPicture = zip => {
          zip.file('theme/theme/_rels/themeOverride1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE}/image" Target="../media/image1.png"/></Relationships>`);
          zip.file('theme/media/image1.png', 'a wall');
        };
        const xml = themeOf(colors + picture);
        const chart = await readWith([4, 0x03, 5], [7, 0x33, await pack(xml, withPicture)], [7, 0x34, mapOf(`<a:overrideClrMapping ${MAP}/>`)]);
        expect(warningsOf(chart.workbook)).to.deep.equal([]);
        const [theme, [image]] = themeIn(chart);
        expect(theme).to.equal(xml);
        expect(chart.texts[image.name]).to.equal('a wall');
        expect(chart.charts[0].xml).to.include(`<c:clrMapOvr ${MAP}/>`);
        // and it is still there after one more time
        const again = await save(await load(await chart.workbook.xlsx.writeBuffer()));
        expect(themeIn({texts: again})[0]).to.equal(xml);
        const plain = await readWith([7, 0x33, await pack(xml)]);
        expect(warningsOf(plain.workbook)).to.deep.equal([['chartParts', 'Sheet1', 1]]);
        expect(themeIn(plain)[0]).to.include('<a:solidFill>').and.not.to.include('blip');
      });

      it('may also be there without a package', async () => {
        const xml = themeOf(colors);
        const map = mapOf('<a:masterClrMapping/>');
        for (const data of [Buffer.from(xml), deflateRawSync(xml)]) {
          // eslint-disable-next-line no-await-in-loop
          const chart = await readWith([7, 0x33, data], [7, 0x34, deflateRawSync(map)]);
          expect(warningsOf(chart.workbook)).to.deep.equal([]);
          expect(themeIn(chart)[0]).to.equal(xml);
          expect(chart.charts[0].xml).not.to.include('clrMapOvr');
        }
      });

      it('is a warning if it is damaged, and never something else', async () => {
        const bad = [
          [7, 0x33, await pack(themeOf(''))],
          [7, 0x33, await pack(themeOf(colors).replace('</a:', '</b:'))],
          [7, 0x33, (await pack(themeOf(colors))).subarray(0, 90)],
          [7, 0x33, deflateRawSync(Buffer.alloc(5 * 1024 * 1024))],
          [7, 0x33, Buffer.from('')],
          [4, 0x33, 7],
          [7, 0x34, mapOf(`<a:overrideClrMapping ${MAP.replace('dk1', 'phClr')}/>`)],
          [7, 0x34, mapOf('')],
          [7, 0x34, Buffer.from('')],
        ];
        for (const added of bad) {
          const chart = await readWith(added); // eslint-disable-line no-await-in-loop
          expect(warningsOf(chart.workbook)).to.deep.equal([['chartParts', 'Sheet1', 1]]);
          expect(themeIn(chart)).to.equal(undefined);
          expect(chart.charts[0].xml).not.to.include('clrMapOvr');
        }
      });
    });

    it('have a limit for all their themes together', async () => {
      const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
      // 3 MB of spaces, 30 times
      const xml = `<a:themeOverride xmlns:a="${DRAWING}"><a:clrScheme name="x"/>${' '.repeat(3 * 1024 * 1024)}</a:themeOverride>`;
      const after = [C.added(2, [7, 0x33, deflateRawSync(xml)])];
      const shapes = Array.from({length: 30}, (_, i) => C.shape(C.chart({groups: [BAR], after}), {id: i + 1}));
      const {workbook, texts} = await read([X.drawing(shapes)]);
      expect(Object.keys(texts).filter(name => /themeOverride/.test(name))).to.have.length(21);
      expect(warningsOf(workbook)).to.deep.equal([['chartParts', 'Sheet1', 9]]);
    });

    it('and one with nothing to show is a warning', async () => {
      const empty = C.chart({groups: [], list: []});
      const {charts, workbook} = await read([X.drawing([C.shape(empty)])]);
      expect(charts).to.have.length(0);
      expect(warningsOf(workbook)).to.deep.equal([['charts', 'Sheet1', 1]]);
      const book = await load(X.container({Workbook: X.stream({globals, sheets: [{name: 'Cells', records: cells}, {name: 'Empty', kind: 2, bof: 0x20, records: empty}]})}));
      expect(warningsOf(book)).to.deep.equal([['chartSheets', undefined, 1]]);
      expect(chartsOf(await save(book))).to.have.length(0);
    });
  });

  describe('of a hostile file', () => {
    it('with too many series, or with too much text, are not read', async () => {
      const many = C.chart({list: Array.from({length: 4097}, (_, i) => C.series(i % 200)), groups: [BAR]});
      expect(warningsOf((await read([X.drawing([C.shape(many)])])).workbook)).to.deep.equal([['charts', 'Sheet1', 1]]);
    });

    it('with records that are very deep, or never end', async () => {
      const deep = cat(...Array.from({length: 5000}, () => cat(record(0x1025, u16(0)), record(0x1033))));
      const {workbook} = await read([X.drawing([C.shape([deep])])]);
      expect(warningsOf(workbook)).to.deep.equal([['charts', 'Sheet1', 1]]);
    });

    it('with cells in the wrong order, or twice', async () => {
      const caches = [record(0x1065, u16(1)), ...[2, 0, 2, 1].map((row, i) => X.number(row, 0, i))];
      const {root} = await readChart({groups: [LINE], after: caches});
      expect(all(all(root, 'val')[0], 'v').map(({text}) => text)).to.deep.equal(['1', '3', '2']);
    });
  });
});
