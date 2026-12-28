// The shapes of Excel 5.0 and 95, that have no OfficeArt: each one is only a record. No program that is
// at hand writes them, so here they are as records, from the Developer's Kit of Office 97. The images
// are in xlwt-images.xls too, that xlwt 1.3.0 for Python wrote.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');
const C = require('./chart-records');
const cfb = require('./cfb');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;

const GROUP = 0;
const LINE = 1;
const RECTANGLE = 2;
const OVAL = 3;
const ARC = 4;
const CHART = 5;
const TEXT = 6;
const PICTURE = 8;
const POLYGON = 9;

const AUTOMATIC = [0, 0, 0, 1];
const LOCKED = 0x10;
const HIDDEN = 0x100;
const VISIBLE = 0x200;
const PRINTED = 0x400;
const SIZED = 2;
const MOVED = 4;
const USUAL = LOCKED | VISIBLE | PRINTED | SIZED | MOVED;

const even = bytes => (bytes.length % 2 ? cat(bytes, u8(0)) : bytes);
// `own` is what this kind has before its name, and `more` what comes after its macro
const object = (kind, id, own, {flags = USUAL, place = [1, 0, 1, 0, 3, 0, 4, 0], name = '', macro = u8(), more = u8()} = {}) => {
  const start = cat(u32(id), u16(kind, id, flags, ...place, macro.length, 0, name.length, 0), own);
  const letters = name ? cat(u8(name.length), Buffer.from(name, 'latin1')) : u8();
  // the place of the padding is in the whole record
  const named = start.length % 2 ? cat(start, letters) : cat(start, even(letters));
  return record(0x5d, named, macro, more);
};
const looks = ({fill = AUTOMATIC, line = AUTOMATIC, frame = 0} = {}) => cat(u8(...fill), u8(...line), u16(frame));
const line = (id, {look = AUTOMATIC, ends = 0, start = 0, ...others} = {}) =>
  object(LINE, id, cat(u8(...look), u16(ends), u8(start, 0)), others);
const box = (kind, id, {fill, line: border, frame, ...others} = {}) => object(kind, id, looks({fill, line: border, frame}), others);
const arc = (id, {fill, line: border, start = 0, ...others} = {}) =>
  object(ARC, id, cat(looks({fill, line: border}).subarray(0, 8), u8(start, 0)), others);
const group = (id, next, others) => object(GROUP, id, cat(u32(0), u16(next), Buffer.alloc(16)), others);
const polygon = (id, points, {state = 1, fill, line: border, ...others} = {}) =>
  cat(
    object(POLYGON, id, cat(looks({fill, line: border}), u16(state), Buffer.alloc(10), u16(points.length), Buffer.alloc(8)), others),
    record(0xa9, u16(...points.flat()))
  );
const NOTHING = [0, 0, 0, 0];
const NO_LINE = [0, 255, 0, 0];
// `source` is a formula with the document or the cells that a picture is from
const picture = (id, image, {fill = NOTHING, line: border = NO_LINE, frame, source = u8(), ...others} = {}) =>
  cat(
    object(PICTURE, id, cat(looks({fill, line: border, frame}), u16(9, 0, 0, source.length, 0, 1, 0, 0)), {...others, more: source}),
    image || u8()
  );
const imageOf = (format, data, system = 1) => record(0x7f, u16(format, system), u32(data.length), data);
// two pixels, red and blue
const DIB = cat(u32(12), u16(2, 1, 1, 24), u8(0, 0, 255, 255, 0, 0, 0, 0));
const BITMAP = imageOf(9, DIB);
const METAFILE = cat(u16(1, 9, 0x300), u32(12), u16(0), u32(3), u16(0), u32(3), u16(0));
const runsOf = runs => cat(...runs.map(([at, font]) => u16(at, font, 0, 0)));
const textOwn = (letters, runs, {flags, turn, link, font, ...look}) =>
  cat(looks(look), u16(letters.length, 0, runs.length * 8, font, 0, flags, turn, 0, link.length, 0, 0, 0, 0));
const text = (id, words, {runs = [[0, 0], [words.length, 0]], flags = 0x212, turn = 0, link = u8(), font = 0, fill, line: border, frame, ...others} = {}) => {
  const letters = Buffer.from(words, 'latin1');
  const own = textOwn(letters, runs, {flags, turn, link, font, fill, line: border, frame});
  return object(TEXT, id, own, {...others, more: cat(even(letters), link, runsOf(runs))});
};

const font5 = (name, {height = 200, flags = 0, color = 0x7fff, weight = 400} = {}) =>
  record(0x31, u16(height, flags, color, weight, 0), u8(0, 0, 0, 0, name.length), Buffer.from(name));
const xf5 = record(0xe0, u16(0, 0, 1, 0x20), Buffer.alloc(8));
const file5 = (records, {globals = [font5('Arial'), xf5], ...more} = {}) =>
  X.container({Book: X.stream({version: 0x500, globals, sheets: [{name: 'Old', records, ...more}]})});

// what comes after the object of a chart
const chartWith = drawn => {
  const list = [C.box(0x1003, u16(1, 1, 3, 3), C.link(0), C.link(1), C.link(2), C.format(0xffff, 0), record(0x1045, u16(0)))];
  const after = [...drawn, record(0x1065, u16(1)), ...[4, 5, 6].map((value, i) => X.number(i, 0, value))];
  return [X.BOF(0x20, 0x500), ...C.chart({list, groups: [C.group(0x1017, u16(0, 150, 0))], after}), X.EOF];
};

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
const partsOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const textOf = name => (zip.files[name] ? zip.files[name].async('string') : '');
  return {xml: await textOf('xl/drawings/drawing1.xml'), inChart: await textOf('xl/drawings/chartShapes1.xml'), textOf};
};
const read = async (records, more) => {
  const workbook = await load(file5(records, more));
  return {workbook, warnings: warningsOf(workbook), ...(await partsOf(workbook))};
};
// one drawing for each shape: what is between two tags
const shapesOf = xml => xml.match(/<xdr:(sp|cxnSp)[ >][^]*?<\/xdr:\1>/g) || [];
const anchorsOf = xml => xml.match(/<xdr:twoCellAnchor[^]*?<\/xdr:twoCellAnchor>/g) || [];
const attributeOf = (xml, tag, name) => {
  const [found = ''] = new RegExp(`<${tag}[ />][^>]*`).exec(xml) || [];
  return (new RegExp(` ${name}="([^"]*)"`).exec(found) || [])[1];
};
const cornersOf = xml => (xml.match(/<xdr:(?:col|row)>\d+/g) || []).map(found => Number(found.slice(9)));
const formOf = xml => attributeOf(xml, 'a:prstGeom', 'prst');
const flipsOf = xml => ['flipH', 'flipV'].map(name => attributeOf(xml, 'a:xfrm', name));
const lineOf = xml => /<a:ln[ >][^]*?<\/a:ln>/.exec(xml)[0];
const fillOf = xml => /<\/a:(?:prst|cust)Geom>(.*?)<a:ln/.exec(xml)[1];
const namesOf = xml => (xml.match(/<(?:xdr|cdr):cNvPr [^>]*/g) || []).map(found => / name="([^"]*)"/.exec(found)[1]);

(engine && engine.name === 'rust' ? describe : describe.skip)('the shapes of Excel 5.0 and 95', () => {
  it('are in the file that comes out, in the same order and place', async () => {
    const {xml, warnings} = await read([
      box(RECTANGLE, 1, {place: [1, 512, 1, 128, 3, 0, 4, 0]}),
      box(OVAL, 2, {name: 'My circle'}),
      line(3),
      text(4, 'Hello'),
      arc(5),
      polygon(6, [[0, 0], [16384, 0], [0, 16384]]),
    ]);
    expect(warnings).to.deep.equal([]);
    expect(namesOf(xml)).to.deep.equal(['Rectangle 1', 'My circle', 'Line 3', 'Text Box 4', 'Arc 5', 'Freeform 6']);
    expect(shapesOf(xml).map(formOf)).to.deep.equal(['rect', 'ellipse', 'line', 'rect', undefined, undefined]);
    const [first] = anchorsOf(xml);
    expect(cornersOf(first)).to.deep.equal([1, 1, 3, 4]);
    // half of a column of 64 pixels, and half of a row of 17 pixels
    expect(first).to.include('<xdr:colOff>304800</xdr:colOff>');
    expect(first).to.include('<xdr:rowOff>80963</xdr:rowOff>');
  });

  it('are hidden, locked and printed as before, and move with the cells or not', async () => {
    const {xml, warnings} = await read([
      box(RECTANGLE, 1),
      box(RECTANGLE, 2, {flags: VISIBLE | PRINTED | MOVED}),
      box(RECTANGLE, 3, {flags: VISIBLE | LOCKED}),
      box(RECTANGLE, 4, {flags: HIDDEN | LOCKED | PRINTED | SIZED}),
      // some programs do not say that a shape is visible
      box(RECTANGLE, 5, {flags: LOCKED | PRINTED | SIZED}),
    ]);
    expect(warnings).to.deep.equal([]);
    const all = anchorsOf(xml);
    expect(all.map(one => attributeOf(one, 'xdr:twoCellAnchor', 'editAs'))).to.deep.equal(['twoCell', 'oneCell', 'absolute', 'twoCell', 'twoCell']);
    expect(all.map(one => attributeOf(one, 'xdr:clientData', 'fLocksWithSheet'))).to.deep.equal([undefined, '0', undefined, undefined, undefined]);
    expect(all.map(one => attributeOf(one, 'xdr:clientData', 'fPrintsWithSheet'))).to.deep.equal([undefined, undefined, '0', undefined, undefined]);
    expect(all.map(one => attributeOf(one, 'xdr:cNvPr', 'hidden'))).to.deep.equal([undefined, undefined, undefined, '1', undefined]);
  });

  it('have their colors, patterns and lines', async () => {
    const {xml} = await read([
      box(RECTANGLE, 1),
      // a solid one takes the color of the pattern: 10 is red, 12 is blue and 13 is yellow
      box(RECTANGLE, 2, {fill: [12, 10, 1, 0], line: [12, 1, 3, 0]}),
      box(RECTANGLE, 3, {fill: [13, 10, 2, 0], line: [12, 255, 1, 0]}),
      box(RECTANGLE, 4, {fill: [13, 10, 0, 0], line: [10, 6, 0, 0]}),
      box(RECTANGLE, 5, {fill: [13, 10, 5, 0], line: [10, 4, 2, 0]}),
      box(RECTANGLE, 6, {line: [10, 7, 1, 0]}),
      box(RECTANGLE, 7, {line: [10, 8, 1, 0]}),
      // this number is that of no line
      box(RECTANGLE, 8, {line: [10, 5, 1, 0]}),
    ]);
    const all = shapesOf(xml);
    const solid = color => `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
    const pattern = (name, fore, back) =>
      `<a:pattFill prst="${name}"><a:fgClr><a:srgbClr val="${fore}"/></a:fgClr><a:bgClr><a:srgbClr val="${back}"/></a:bgClr></a:pattFill>`;
    expect(all.map(fillOf)).to.deep.equal([
      solid('FFFFFF'),
      solid('FF0000'),
      pattern('pct50', 'FF0000', 'FFFF00'),
      '<a:noFill/>',
      pattern('dkHorz', 'FF0000', 'FFFF00'),
      solid('FFFFFF'),
      solid('FFFFFF'),
      solid('FFFFFF'),
    ]);
    const lines = all.map(lineOf);
    expect(lines.map(one => attributeOf(one, 'a:ln', 'w'))).to.deep.equal(['12700', '38100', undefined, '3175', '25400', '12700', '12700', undefined]);
    expect(lines.map(one => attributeOf(one, 'a:prstDash', 'val'))).to.deep.equal([undefined, 'lgDash', undefined, undefined, 'lgDashDotDot', undefined, undefined, undefined]);
    expect(lines[0]).to.include(solid('000000'));
    expect(lines[1]).to.include(solid('0000FF'));
    expect(lines[2]).to.equal('<a:ln><a:noFill/></a:ln>');
    expect(lines[7]).to.equal('<a:ln><a:noFill/></a:ln>');
    // lines of points, that are lighter
    expect(attributeOf(lines[3], 'a:alpha', 'val')).to.equal('75000');
    expect(attributeOf(lines[5], 'a:alpha', 'val')).to.equal('50000');
    expect(attributeOf(lines[6], 'a:alpha', 'val')).to.equal('25000');
  });

  it('go from any corner, with their arrows', async () => {
    const {xml} = await read([
      line(1, {start: 0}),
      line(2, {start: 1, ends: 0x001}),
      line(3, {start: 2, ends: 0x202}),
      line(4, {start: 3, ends: 0x124}),
      line(5, {ends: 0x003}),
      ...[0, 1, 2, 3].map(start => arc(6 + start, {start})),
    ]);
    const all = shapesOf(xml);
    const flips = [[undefined, undefined], ['1', undefined], ['1', '1'], [undefined, '1']];
    expect(all.slice(0, 4).map(flipsOf)).to.deep.equal(flips);
    expect(all.slice(5).map(flipsOf)).to.deep.equal(flips);
    const arrows = all.slice(0, 5).map(one => (one.match(/<a:(?:head|tail)End[^>]*>/g) || []).join(''));
    expect(arrows).to.deep.equal([
      '',
      '<a:tailEnd type="arrow" w="sm" len="sm"/>',
      '<a:tailEnd type="triangle" w="sm" len="lg"/>',
      '<a:headEnd type="triangle" w="lg" len="med"/><a:tailEnd type="triangle" w="lg" len="med"/>',
      '<a:headEnd type="arrow" w="sm" len="sm"/><a:tailEnd type="arrow" w="sm" len="sm"/>',
    ]);
  });

  it('have round corners and a shadow', async () => {
    const {xml, warnings} = await read([
      // 128 pixels and 51 pixels: a circle of 17 pixels is a sixth of the half that it can have
      box(RECTANGLE, 1, {frame: 1 | (17 << 2)}),
      box(RECTANGLE, 2, {frame: 2}),
      box(OVAL, 3, {frame: 3}),
      box(RECTANGLE, 4, {frame: 1 | (255 << 2)}),
      box(RECTANGLE, 5, {frame: 1}),
      text(6, 'round', {frame: 1 | (17 << 2)}),
    ]);
    expect(warnings).to.deep.equal([]);
    const all = shapesOf(xml);
    expect(all.map(formOf)).to.deep.equal(['roundRect', 'rect', 'ellipse', 'roundRect', 'roundRect', 'roundRect']);
    expect(all.map(one => attributeOf(one, 'a:gd', 'fmla'))).to.deep.equal(['val 16667', undefined, undefined, 'val 50000', 'val 16667', 'val 16667']);
    expect(attributeOf(all[5], 'xdr:cNvSpPr', 'txBox')).to.equal('1');
    expect(all[5]).to.include('<a:t>round</a:t>');
    expect(all.map(one => /<a:outerShdw[^>]*><a:srgbClr val="(\w+)"/.exec(one)).map(found => found && found[1])).to.deep.equal([null, '000000', '000000', null, null, null]);
  });

  it('have the points that the user drew', async () => {
    const points = [[0, 0], [16384, 8192], [4096, 16384]];
    const {xml, warnings} = await read([
      polygon(1, points),
      polygon(2, points, {state: 0, fill: [9, 9, 0, 0]}),
      polygon(3, points, {state: 0x100}),
      // points without a polygon
      box(RECTANGLE, 4),
      record(0xa9, u16(1, 2, 3, 4)),
    ]);
    expect(warnings).to.deep.equal([]);
    const all = shapesOf(xml);
    expect(all).to.have.length(4);
    const [first] = all;
    const size = ['w', 'h'].map(name => Number(attributeOf(first, 'a:path', name)));
    const places = first.match(/<a:pt [^>]*/g).map(point => [Number(attributeOf(point, 'a:pt', 'x')) / size[0], Number(attributeOf(point, 'a:pt', 'y')) / size[1]]);
    expect(places).to.deep.equal([[0, 0], [1, 0.5], [0.25, 1]]);
    expect(all.map(one => one.includes('<a:close/>'))).to.deep.equal([true, false, true, false]);
  });

  it('have a text with its fonts, place and turn, and the cell that it is from', async () => {
    const link = cat(u16(4), u32(0), u8(0x44), u16(2), u8(1));
    const globals = [record(0x42, u16(1251)), font5('Arial'), font5('Courier New', {height: 280, weight: 700, color: 10}), xf5];
    const {xml, warnings} = await read(
      [
        text(1, '\xcf\xf0\xe8\xe2\xe5\xf2 odd', {runs: [[0, 0], [6, 1], [10, 0]], flags: 0x24 | 0x200}),
        text(2, 'up', {turn: 2, flags: 0x80 | 0x36, link}),
        text(3, 'one\ntwo', {name: 'odd'}),
        text(4, '', {runs: [], font: 1}),
        text(5, 'no fonts', {runs: [], font: 1}),
      ],
      {globals}
    );
    expect(warnings).to.deep.equal([]);
    const all = shapesOf(xml);
    expect(all).to.have.length(5);
    expect(all.map(one => (one.match(/<a:t>[^<]*/g) || []).map(found => found.slice(5)))).to.deep.equal([['Привет', ' odd'], ['up'], ['one', 'two'], [], ['no fonts']]);
    expect(all[0].match(/<a:rPr[^>]*/g).map(run => attributeOf(run, 'a:rPr', 'sz'))).to.deep.equal(['1000', '1400']);
    expect(all[0]).to.match(/typeface="Courier New"/);
    expect(attributeOf(all[0], 'a:pPr', 'algn')).to.equal('ctr');
    expect(attributeOf(all[0], 'a:bodyPr', 'anchor')).to.equal('ctr');
    expect(attributeOf(all[0], 'xdr:cNvSpPr', 'txBox')).to.equal('1');
    expect(attributeOf(all[1], 'a:bodyPr', 'vert')).to.equal('vert270');
    expect(all[1]).to.include('<a:spAutoFit/>');
    expect(attributeOf(all[1], 'xdr:sp', 'textlink')).to.equal('$B$3');
    expect(attributeOf(all[1], 'xdr:sp', 'fLocksText')).to.equal('0');
    expect(attributeOf(all[4], 'a:rPr', 'sz')).to.equal('1400');
  });

  it('have a turned text at the same side of the box', async () => {
    // to the left and up, and to the right and down
    const flags = [0x212, 0x236];
    const {xml} = await read([0, 1, 2, 3].flatMap(turn => flags.map((flag, i) => text(turn * 2 + i + 1, 'side', {turn, flags: flag}))));
    const placed = shapesOf(xml).map(one => [attributeOf(one, 'a:pPr', 'algn'), attributeOf(one, 'a:bodyPr', 'anchor')]);
    expect(placed).to.deep.equal([
      ['l', 't'], ['r', 'b'],
      ['l', 't'], ['r', 'b'],
      ['r', 't'], ['l', 'b'],
      ['l', 'b'], ['r', 't'],
    ]);
  });

  it('have a text that goes on in another record, with its fonts at the end of the first one or after it', async () => {
    const words = 'abcdefgh'.repeat(20);
    const runs = [[0, 0], [160, 0]];
    const own = letters => textOwn(letters, runs, {flags: 0x212, turn: 0, link: u8(), font: 0});
    const letters = Buffer.from(words);
    const {xml, warnings} = await read([
      object(TEXT, 1, own(letters), {more: cat(letters.subarray(0, 100), runsOf(runs))}),
      record(0x3c, letters.subarray(100)),
      object(TEXT, 2, own(letters), {more: letters.subarray(0, 60)}),
      record(0x3c, letters.subarray(60), runsOf(runs)),
      // its fonts are not there
      object(TEXT, 3, own(letters), {more: letters}),
    ]);
    expect(warnings).to.deep.equal([['shapeParts', 1]]);
    expect(xml.match(/<a:t>[^<]*/g).map(found => found.slice(5))).to.deep.equal([words, words, words]);
  });

  it('are in groups in groups, that end where the next one says', async () => {
    const whole = [1, 0, 1, 0, 9, 0, 17, 0];
    const {xml, warnings} = await read([
      group(1, 7, {place: whole, name: 'Outer'}),
      box(RECTANGLE, 2, {place: [1, 0, 1, 0, 3, 0, 5, 0]}),
      group(3, 6, {place: [5, 0, 5, 0, 9, 0, 17, 0], name: 'Inner'}),
      box(OVAL, 4, {place: [5, 0, 5, 0, 7, 0, 9, 0]}),
      line(5, {place: [7, 0, 9, 0, 9, 0, 17, 0]}),
      box(OVAL, 6, {place: [3, 0, 13, 0, 5, 0, 17, 0]}),
      box(RECTANGLE, 7),
      // both end with the last object
      group(8, 0, {place: whole}),
      group(9, 0, {place: whole}),
      box(RECTANGLE, 10),
    ]);
    expect(warnings).to.deep.equal([]);
    const all = anchorsOf(xml);
    expect(all.map(namesOf)).to.deep.equal([
      ['Outer', 'Rectangle 2', 'Inner', 'Oval 4', 'Line 5', 'Oval 6'],
      ['Rectangle 7'],
      ['Group 8', 'Group 9', 'Rectangle 10'],
    ]);
    expect(all[0]).to.match(/name="Inner"[^]*name="Line 5"[^]*<\/xdr:cxnSp><\/xdr:grpSp><xdr:sp [^]*name="Oval 6"/);
    // each has its own place in the sheet, and the group does not change it
    const column = 64 * 9525;
    const row = 255 * 635;
    const places = (all[0].match(/<a:(?:off|ext) [^>]*/g) || []).map(found => found.match(/\d+/g).map(Number));
    expect(places).to.deep.equal(
      [[1, 1, 8, 16], [1, 1, 2, 4], [5, 5, 4, 12], [5, 5, 2, 4], [7, 9, 2, 8], [3, 13, 2, 4]].flatMap(([x, y, cx, cy]) => [
        [x * column, y * row],
        [cx * column, cy * row],
      ])
    );
  });

  it('keep the order with the charts, that have a name and flags too', async () => {
    const own = cat(looks(), u16(0), Buffer.alloc(16));
    const {xml, warnings} = await read([
      box(RECTANGLE, 1),
      object(CHART, 2, own, {name: 'My chart', flags: VISIBLE | PRINTED}),
      ...chartWith([]),
      box(OVAL, 3),
    ]);
    expect(warnings).to.deep.equal([]);
    expect(namesOf(xml)).to.deep.equal(['Rectangle 1', 'My chart', 'Oval 3']);
    const [, second] = anchorsOf(xml);
    expect(second).to.include('<xdr:graphicFrame');
    expect(second).to.include('<xdr:clientData fLocksWithSheet="0"/>');
  });

  it('are in a chart, in parts of its size', async () => {
    const drawn = [
      // only the second number of each has the place
      box(RECTANGLE, 1, {place: [0, 400, 0, 800, 0, 1200, 0, 2000]}),
      group(2, 0, {place: [0, 2000, 0, 2000, 0, 4000, 0, 4000]}),
      box(OVAL, 3, {place: [0, 2000, 0, 2000, 0, 3000, 0, 4000], flags: VISIBLE | PRINTED}),
    ];
    const {inChart, warnings} = await read([
      object(CHART, 9, cat(looks(), Buffer.alloc(18)), {place: [0, 0, 0, 0, 9, 0, 20, 0]}),
      ...chartWith(drawn),
    ]);
    expect(warnings).to.deep.equal([['shapeLocks', 1]]);
    expect(namesOf(inChart)).to.deep.equal(['Rectangle 1', 'Group 2', 'Oval 3']);
    // the chart says that it has 400 points
    const width = 400;
    const [left] = inChart.match(/<cdr:x>[\d.]+/g).map(found => Number(found.slice(7)));
    expect(left).to.be.closeTo((0.1 * (width - 8) + 4) / width, 1e-5);
    const places = inChart.match(/<a:(?:off|ext) [^>]*/g).map(found => found.match(/\d+/g).map(Number));
    // the oval has the left half of its group
    expect(places[4]).to.deep.equal(places[2]);
    expect(places[5][0] / places[3][0]).to.be.closeTo(0.5, 1e-4);
    expect(places[5][1]).to.equal(places[3][1]);
  });

  it('are in a workbook of Excel 97 too, as some programs write them', async () => {
    // the number of the objects is the one that starts the others there
    const many = object(LINE, 0x15, cat(u8(...AUTOMATIC), u16(0), u8(0, 0)));
    const shapes = X.drawing([{type: 1, anchor: [0, 1, 0, 1, 0, 2, 0, 2, 0], object: X.object(2, 1)}]);
    const workbook = await load(X.file([shapes, many, box(RECTANGLE, 2, {name: 'caf\xe9'})]));
    expect(warningsOf(workbook)).to.deep.equal([]);
    const {xml} = await partsOf(workbook);
    expect(namesOf(xml)).to.deep.equal(['Rectangle 1', 'Line 21', 'café']);
  });

  it('are the same after the file is read and saved again', async () => {
    const {workbook, xml} = await read([group(1, 4), box(RECTANGLE, 2, {fill: [13, 10, 2, 0]}), text(3, 'Hello'), line(4)]);
    const again = await load(await workbook.xlsx.writeBuffer());
    expect((await partsOf(again)).xml).to.equal(xml);
    const without = await load(file5([line(1)]), {ignoreNodes: ['drawing']});
    expect((await partsOf(without)).xml).to.equal('');
  });

  it('run their macro', async () => {
    const macro = cat(u16(15), u32(0), u8(0x43), u16(1), Buffer.alloc(12), u8(0));
    const name = record(0x18, u16(0x0c), u8(0, 5), u16(0, 0, 0), u8(0, 0, 0, 0), Buffer.from('Macro'));
    const {xml, warnings} = await read([box(RECTANGLE, 1, {macro, name: 'odd'}), box(OVAL, 2, {macro: cat(u16(1), u32(0), u8(0xff, 0))})], {
      globals: [font5('Arial'), xf5, name],
    });
    expect(attributeOf(xml, 'xdr:sp', 'macro')).to.equal('[0]!Macro');
    // one that is not known
    expect(warnings.filter(([feature]) => feature === 'shapeParts')).to.deep.equal([['shapeParts', 1]]);
  });

  describe('that are pictures', () => {
    const mediaOf = workbook => workbook.model.media.map(({extension, buffer}) => [extension, Buffer.from(buffer)]);

    it('of xlwt, in a workbook of Excel 97', async () => {
      const workbook = await load(fs.readFileSync(path.join(__dirname, 'data/xls/xlwt-images.xls')));
      expect(warningsOf(workbook)).to.deep.equal([]);
      const [sheet, other] = workbook.worksheets;
      const placeOf = ({imageId, range: {tl, br}}) => [imageId, tl.nativeCol, tl.nativeRow, br.nativeCol, br.nativeRow];
      expect(sheet.getImages().map(placeOf)).to.deep.equal([[0, 1, 2, 2, 5], [1, 3, 8, 3, 9], [0, 1, 12, 1, 13]]);
      // the same image is in the file only once
      expect(other.getImages().map(placeOf)).to.deep.equal([[1, 0, 0, 0, 0]]);
      const media = mediaOf(workbook);
      expect(media.map(([extension]) => extension)).to.deep.equal(['bmp', 'bmp']);
      const sizes = media.map(([, data]) => [data.toString('latin1', 0, 2), data.readUInt32LE(2) === data.length, data.readUInt16LE(18), data.readUInt16LE(20)]);
      expect(sizes).to.deep.equal([['BM', true, 90, 60], ['BM', true, 7, 5]]);
      // the pixels that were given to xlwt, from the last row on: blue, green and red
      const pixels = [4, 3, 2, 1, 0].map(y => cat(...[0, 1, 2, 3, 4, 5, 6].map(x => u8(200, y * 50, x * 36)), u8(0, 0, 0)));
      expect(media[1][1].subarray(26).equals(cat(...pixels))).to.equal(true);
      const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
      expect(Object.keys(zip.files).filter(name => /media\/./.test(name))).to.have.length(2);
      const again = await load(await workbook.xlsx.writeBuffer());
      expect(again.worksheets.map(one => one.getImages().map(placeOf))).to.deep.equal([sheet, other].map(one => one.getImages().map(placeOf)));
    });

    it('with their line, color, shadow, name and what else ExcelJS does not know', async () => {
      const {workbook, xml, warnings} = await read([
        picture(1, BITMAP),
        picture(2, BITMAP, {name: 'Logo', line: [12, 1, 2, 0], fill: [13, 10, 1, 0], frame: 2}),
        picture(3, BITMAP, {frame: 1}),
        picture(4, BITMAP, {flags: VISIBLE | PRINTED}),
      ]);
      expect(warnings).to.deep.equal([]);
      expect(workbook.worksheets[0].getImages()).to.have.length(4);
      expect(mediaOf(workbook)).to.deep.equal([['bmp', cat(Buffer.from('BM'), u32(DIB.length + 14, 0, 26), DIB)]]);
      const all = xml.match(/<xdr:pic[ >][^]*?<\/xdr:pic>/g);
      expect(all).to.have.length(4);
      expect(namesOf(all[1])).to.deep.equal(['Logo']);
      expect(all[1]).to.include('</a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln w="25400">');
      expect(all[1]).to.match(/<a:ln w="25400"><a:solidFill><a:srgbClr val="0000FF"\/>.*<\/a:ln><a:effectLst><a:outerShdw/);
      expect(all.map(formOf)).to.deep.equal(['rect', 'rect', 'roundRect', 'rect']);
      expect(anchorsOf(xml)[3]).to.include('fLocksWithSheet="0"');
    });

    it('of Windows and of a Macintosh', async () => {
      const mac = cat(u16(20), Buffer.alloc(8), u8(0, 0x11, 2, 0xff), Buffer.alloc(8));
      const {workbook, warnings} = await read([
        // 50 millimeters by 25
        picture(1, imageOf(2, cat(u16(8, 5000, 2500, 0), METAFILE))),
        picture(2, imageOf(2, cat(u16(8, 0, 2500, 0), METAFILE))),
        picture(3, imageOf(2, mac, 2)),
      ]);
      expect(warnings).to.deep.equal([]);
      const [first, second, third] = mediaOf(workbook);
      expect(first[0]).to.equal('wmf');
      const words = [0xcdd7, 0x9ac6, 0, 0, 0, 5000, 2500, 2540, 0, 0];
      const sum = words.reduce((all, word) => all ^ word, 0); // eslint-disable-line no-bitwise
      expect(first[1].equals(cat(u16(...words, sum), METAFILE))).to.equal(true);
      expect(second[1].readUInt16LE(10)).to.equal(2540);
      expect(third[0]).to.equal('pict');
      expect(third[1].equals(cat(Buffer.alloc(512), mac))).to.equal(true);
    });

    it('in a group, and the background of the sheet', async () => {
      const {workbook, xml, warnings} = await read([
        group(1, 4),
        picture(2, BITMAP),
        box(RECTANGLE, 3),
        picture(4, BITMAP, {name: '__BkgndObj', flags: HIDDEN}),
        box(OVAL, 5),
      ]);
      expect(warnings).to.deep.equal([]);
      expect(namesOf(xml)).to.deep.equal(['Group 1', 'Picture 2', 'Rectangle 3', 'Oval 5']);
      expect(workbook.worksheets[0].getBackgroundImageId()).to.be.a('number');
    });

    it('in a chart', async () => {
      const own = object(CHART, 9, cat(looks(), Buffer.alloc(18)), {place: [0, 0, 0, 0, 9, 0, 20, 0]});
      const {inChart, warnings, textOf} = await read([own, ...chartWith([picture(1, BITMAP, {place: [0, 400, 0, 800, 0, 1200, 0, 2000]})])]);
      expect(warnings).to.deep.equal([]);
      expect(inChart).to.include('<cdr:pic');
      expect(await textOf('xl/drawings/_rels/chartShapes1.xml.rels')).to.match(/media\/image1\.bmp/);
    });

    it('are in the warnings if nobody knows them, or if they are from a document', async () => {
      const {xml, warnings} = await read([
        picture(1),
        picture(2, imageOf(14, DIB)),
        picture(3, imageOf(9, DIB.subarray(0, 8))),
        picture(4, imageOf(2, cat(u16(8, 1, 1, 0), DIB))),
        picture(5, record(0x7f, u16(9))),
        picture(6, BITMAP, {source: cat(u16(5), u32(0), u8(2, 0, 0, 0, 0, 0))}),
        // an image without a picture
        BITMAP,
        box(RECTANGLE, 7),
      ]);
      expect(Object.fromEntries(warnings)).to.deep.equal({images: 5, embeddedObjects: 1});
      expect(namesOf(xml).slice(-1)).to.deep.equal(['Rectangle 7']);
    });

    describe('of a document', () => {
      const none = size => Buffer.alloc(size);
      const letters = words => Buffer.from(words, 'latin1');
      const formulaOf = tokens => even(cat(u16(tokens.length), u32(0), tokens));
      // the number of a folder in the file, and the name of the program
      const inside = (name, number) => {
        const place = even(cat(u16(5), u32(0), u8(2, 0, 0, 0, 0, 0), u16(name.length), letters(name)));
        return cat(place, u32(number));
      };
      // the size of the formula does not have the number
      const drawn = (id, source, {flags = 1, format = 2, size = source.length, ...others} = {}) => {
        const own = cat(looks({fill: NOTHING, line: NO_LINE, ...others}), u16(format, 0, 0, size, 0, flags, 0, 0));
        return cat(object(PICTURE, id, own, {...others, more: source}), BITMAP);
      };
      const document = (id, name, number, more) => {
        const source = inside(name, number);
        return drawn(id, source, {size: source.length - 4, ...more});
      };
      const DOCUMENT = {WordDocument: Buffer.alloc(5000, 1), '\u0001Ole': Buffer.alloc(20, 2)};
      const save = async (records, {folders = {}, globals = [], sheets = []} = {}) => {
        const list = [{name: 'Old', records}, ...sheets];
        const book = X.stream({version: 0x500, globals: [font5('Arial'), xf5, ...globals], sheets: list});
        const workbook = await load(X.container({Book: book, ...folders}));
        const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
        const textOf = name => zip.files[name].async('string');
        return {
          workbook,
          zip,
          warnings: warningsOf(workbook),
          sheet: await textOf('xl/worksheets/sheet1.xml'),
          vml: zip.files['xl/drawings/vmlDrawing1.vml'] ? await textOf('xl/drawings/vmlDrawing1.vml') : '',
        };
      };
      const attributes = (xml, tag) => (xml.match(new RegExp(`<mc:Choice[^>]*><oleObject [^>]*><objectPr[^>]*>`, 'g')) || []).map(
        one => Object.fromEntries(Array.from(new RegExp(`<${tag} [^>]*>`).exec(one)[0].matchAll(/ ([\w:]+)="([^"]*)"/g), ([, name, value]) => [name, value]))
      );

      it('have the document, its program, picture, place and macro', async () => {
        const globals = [record(0x18, u16(0x0e), u8(0, 3), u16(0, 0, 0), u8(0, 0, 0, 0), letters('Run'))];
        const macro = formulaOf(cat(u8(0x43), u16(1), none(12)));
        const records = [
          document(1, 'Word.Document.6', 0x1a2b),
          document(2, 'Excel.Sheet.5', 0x1a2c, {name: 'Table', macro, format: 9, flags: 4, fill: AUTOMATIC, line: AUTOMATIC}),
        ];
        const folders = {MBD00001A2B: DOCUMENT, MBD00001A2C: {Book: Buffer.alloc(4200, 3)}};
        const {workbook, zip, warnings, sheet, vml} = await save(records, {folders, globals});
        expect(warnings.filter(([name]) => name !== 'definedNames')).to.deep.equal([]);
        // the picture is that of the object
        expect(workbook.worksheets[0].getImages()).to.deep.equal([]);
        const [first, second] = attributes(sheet, 'oleObject');
        expect(first).to.include({progId: 'Word.Document.6'}).and.to.not.have.any.keys('dvAspect', 'link');
        expect(second).to.include({progId: 'Excel.Sheet.5', dvAspect: 'DVASPECT_ICON'});
        const [one, two] = attributes(sheet, 'objectPr');
        expect(one).to.include({autoFill: '0', autoLine: '0'}).and.to.not.have.any.keys('autoPict', 'macro');
        expect(two).to.include({autoPict: '0', macro: '[0]!Run'}).and.to.not.have.any.keys('autoFill', 'autoLine');
        expect(vml.match(/<x:CF>\w+/g)).to.deep.equal(['<x:CF>Pict', '<x:CF>Bitmap']);
        expect(vml.match(/<x:Anchor>[^<]*/g)).to.have.length(2);
        const {files} = cfb(await zip.files['xl/embeddings/oleObject1.bin'].async('nodebuffer'));
        expect(Object.keys(files).sort()).to.deep.equal(Object.keys(DOCUMENT).sort());
        expect(files.WordDocument.equals(DOCUMENT.WordDocument)).to.equal(true);
        const other = cfb(await zip.files['xl/embeddings/oleObject2.bin'].async('nodebuffer')).files;
        expect(other.Book.equals(Buffer.alloc(4200, 3))).to.equal(true);
        expect(Object.keys(zip.files).filter(name => /media\/./.test(name))).to.have.length(1);
      });

      it('that is in another file, or cells of the workbook', async () => {
        const place = 'Word.Document.6\x03C:\\my docs\\a.doc';
        const item = (name, flags) => record(0x23, u16(flags), u32(7), u8(name.length), letters(name));
        const globals = [
          record(0x16, u16(1)),
          record(0x17, u8(place.length), letters(place)),
          item('!OLE_LINK1', 0x12),
          item('\'', 0x12),
        ];
        const linkTo = number => formulaOf(cat(u8(0x59), u16(1), none(8), u16(number), none(12)));
        const cells = [
          formulaOf(cat(u8(0x25), u16(0, 2), u8(1, 2))),
          formulaOf(cat(u8(0x3b), u16(0xfffe), none(8), u16(1, 1, 3, 4), u8(0, 1))),
        ];
        const records = [drawn(1, linkTo(2), {flags: 3}), drawn(2, linkTo(1), {flags: 3}), ...cells.map((source, i) => drawn(3 + i, source))];
        const {warnings, sheet, zip} = await save(records, {globals, sheets: [{name: 'Other', records: []}]});
        // the link to a part of a document
        expect(warnings).to.deep.equal([['embeddedObjects', 1]]);
        const links = attributes(sheet, 'oleObject');
        expect(links).to.have.length(1);
        expect(links[0]).to.include({progId: 'Word.Document.6', link: '[1]!&apos;&apos;&apos;&apos;', oleUpdate: 'OLEUPDATE_ALWAYS'});
        const drawing = await zip.files['xl/drawings/drawing1.xml'].async('string');
        expect(drawing.match(/cellRange="[^"]*"/g)).to.deep.equal(['cellRange="$B$1:$C$3"', 'cellRange="Other!$A$4:$B$5"']);
      });

      it('that is not there or is cut is only the picture, with a warning', async () => {
        const {workbook, warnings} = await save([
          document(1, 'Word.Document.6', 5),
          drawn(2, formulaOf(u8(0x1e, 5, 0))),
          drawn(3, inside('Word.Document.6', 6).subarray(0, 12)),
        ]);
        expect(warnings).to.deep.equal([['embeddedObjects', 3]]);
        expect(workbook.worksheets[0].getImages()).to.have.length(3);
        const whole = document(1, 'Word.Document.6', 0x1a2b).subarray(4, -BITMAP.length);
        const kinds = new Set();
        for (let size = 0; size < whole.length; size += 3) {
          const {warnings: found} = await save([record(0x5d, whole.subarray(0, size)), BITMAP], {folders: {MBD00001A2B: DOCUMENT}}); // eslint-disable-line no-await-in-loop
          expect(found, size).to.have.length(1);
          kinds.add(found[0][0]);
        }
        expect([...kinds]).to.deep.equal(['shapes', 'embeddedObjects']);
      });
    });

    it('of Excel 97 keep their color and shadow too', async () => {
      const blip = {kind: 0xf01f, instance: 0x7a8, data: cat(Buffer.alloc(17), DIB)};
      const one = props => ({type: 75, anchor: [0, 1, 0, 1, 0, 2, 0, 2, 0], object: X.object(8, 1), props: [[260, 1], ...props]});
      const workbook = await load(
        X.file([X.drawing([one([]), one([[385, 0x0000ff], [447, 0x100010], [575, 0x20002]])])], {globals: [X.font('Arial'), X.xf(), X.pictures([blip])]})
      );
      expect(warningsOf(workbook)).to.deep.equal([]);
      const {xml} = await partsOf(workbook);
      const [plain, other] = xml.match(/<xdr:pic[ >][^]*?<\/xdr:pic>/g);
      expect(plain).not.to.match(/solidFill|effectLst/);
      expect(other).to.match(/<\/a:prstGeom><a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill><a:effectLst>/);
    });
  });

  it('are in the warnings if they are not read', async () => {
    const cut = box(RECTANGLE, 4);
    const {xml, warnings} = await read([
      object(7, 2, Buffer.alloc(30)),
      box(RECTANGLE, 3),
      // it says that it has fewer bytes than it needs
      record(0x5d, cut.subarray(4, 40)),
      record(0x5d, u16(1)),
      object(30, 5, Buffer.alloc(40)),
      // the arrow of a filter, and a list
      object(20, 6, Buffer.alloc(76), {flags: 0x8000}),
      object(20, 7, cat(Buffer.alloc(76), u16(0, 0, 0, 0, 0, 0, 0, 2))),
      object(20, 8, cat(Buffer.alloc(76), u16(0, 0, 0, 0, 0, 0, 0, 0, 0, 0))),
      // a comment
      object(25, 9, Buffer.alloc(40)),
    ]);
    expect(namesOf(xml)).to.deep.equal(['Rectangle 3', 'Drop Down 8']);
    expect(Object.fromEntries(warnings)).to.deep.equal({formControls: 1, shapes: 3});
  });

  it('do not make a hostile file slow or big', async function() {
    this.timeout(20000);
    // groups that never end
    const {xml, warnings} = await read(Array.from({length: 300}, (_, i) => group(i + 1, 9999)).concat(box(RECTANGLE, 9000)));
    expect(warnings).to.deep.equal([['shapes', 200]]);
    expect(namesOf(xml)).to.have.length(101);
    // the end is for all of them
    const flat = await read(Array.from({length: 2000}, (_, i) => (i % 2 ? box(RECTANGLE, 7) : group(i, 7))));
    expect(namesOf(flat.xml)).to.have.length(1000);
  });
});
