// Breaks .xls files at random and reads them:
//   OXCEL_ENGINE=rust node scripts/fuzz-xls.js [first seed] [how many] [more .xls files]
// Each one must give a workbook that can be saved and opened again, or an error. Never a panic, never a process that
// ends, and never more than a few seconds. It tells the most memory of the whole process.
const fs = require('fs');
const zlib = require('zlib');
const path = require('path');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');
const ExcelJS = require('../lib/exceljs.nodejs');
const {isXls} = require('../lib/xls');
const X = require('../spec/oxcel/xls-file');
const C = require('../spec/oxcel/chart-records');

const FILE = path.join(__dirname, '../spec/oxcel/data/formats.xls');
const FOLDER = path.join(__dirname, '../spec/oxcel/data/xls');
const MORE = ['charts.xls', 'macros.xls', 'objects.xls', 'page.xls', 'presets.xls', 'rules.xls', 'shapes.xls'];
const SLOW_MS = 4000;
const MAX_MB = 64;

const random = seed => () => {
  seed += 0x6d2b79f5;
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
  // eslint-disable-next-line operator-assignment
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
};

// a file with the records that LibreOffice does not write
const own = () => {
  const {u8, u16, u32, cat, record} = X;
  const link = cat(u8(1), u16(0, 1));
  const tokens = cat(u8(0x4c), u16(0, 0xc0ff), u8(0x1e), u16(2), u8(5));
  const globals = [X.font('Arial'), X.format(164, 'dd/mm/yyyy'), X.xf(), X.xf({format: 164}), record(0x1ae, u16(1, 0x401)), record(0x17, u16(1, 0, 0, 0))];
  const texts = record(0xfc, u32(3, 3), X.text16('one'), u16(4), u8(9), u16(1), X.u8(65, 0, 66, 0, 67, 0, 68, 0), u16(2, 0), X.text16('three'));
  const records = [
    record(0x208, u16(0, 0, 9, 600, 0, 0), u32(0x1c0)),
    record(0x7d, u16(0, 5, 4000, 0, 0, 0)),
    X.number(0, 0, 45000.5, 1),
    X.formula(0, 1, link, {result: 2}),
    record(0x4bc, u16(0, 2), u8(1, 1, 0, 3), u16(9), tokens),
    X.formula(1, 1, link, {result: 4}),
    X.formula(2, 1, link, {result: 6}),
    X.formula(3, 1, cat(u8(1), u16(3, 1)), {result: 6}),
    record(0x221, u16(3, 5), u8(1, 1), u16(0), u32(0), u16(3), u8(0x1e), u16(7)),
    X.formula(4, 1, cat(u8(0x60), Buffer.alloc(7), u8(0x42, 1), u16(4)), {extra: cat(u8(1), u16(0), u8(2), X.text16('a'), u8(1), X.f64(5))}),
    X.formula(5, 1, cat(u8(0x3b), u16(0, 0, 9, 0xc000, 0xc001), u8(0x19, 0x10), u16(0)), {result: cat(u8(0, 0, 0, 0, 0, 0), u16(0xffff))}),
    record(0x207, X.text16('result')),
    record(0xbd, u16(7, 0, 0), u32(6), u16(1), u32(0x3ff80000), u16(1)),
    record(0xbe, u16(8, 0, 1, 1, 1, 2)),
    X.shared(9, 0, 1),
    X.label(9, 1, 'text \u{1F600}'),
    record(0xd6, u16(9, 2, 0), X.text16('rich'), u16(1, 2, 0)),
    record(0xe5, u16(2, 0, 1, 3, 4, 5, 9, 3, 3)),
    record(0x1b8, u16(9, 9, 0, 0), Buffer.alloc(16), u32(2, 8, 4), Buffer.from('A\u0031\u0032\0', 'utf16le')),
  ];
  return X.container({Workbook: X.stream({sheets: [{name: 'One', records}, {name: 'Two', records: records.slice(2)}], globals, after: [texts]})});
};

// what a sheet has around its cells
const around = () => {
  const {u8, u16, u32, f64, cat, record} = X;
  const future = (kind, ...data) => record(kind, u16(kind, 0), Buffer.alloc(8), ...data);
  const packed = zlib.deflateSync(Buffer.alloc(5000, 7));
  const emf = cat(Buffer.alloc(16), u32(5000, 0, 0, 90, 90, 9000, 9000, packed.length), u8(0, 254), packed);
  const pictures = X.pictures([{kind: 0xf01a, instance: 0x3d4, data: emf}, {kind: 0xf01e, instance: 0x6e0, data: Buffer.alloc(90, 1)}]);
  const anchor = [2, 1, 0, 1, 0, 3, 0, 5, 0];
  const comment = {type: 202, anchor, object: X.object(25, 3, {more: [u16(13, 22), Buffer.alloc(22)]}), text: X.boxText('one\ntwo', [[0, 0], [4, 0], [7, 0]])};
  const look = cat(u32(0x2c000000), u16(0), Buffer.alloc(118, 1), Buffer.alloc(8, 17), u32(0x02000c00));
  const rgb = cat(u32(2, 255), f64(0.5));
  const limit = kind => cat(u8(kind), u16(0), kind === 5 ? f64(50) : u8());
  const rule12 = (kind, ...values) =>
    record(0x87a, u16(0x87a, 0), Buffer.alloc(8), u8(kind, 0), u32(0, 0), u16(0), u16(0), u8(1), u16(kind, 2), u8(16), Buffer.alloc(16), ...values);
  const reference = cat(u8(0x4c), u16(0, 0xc000), u8(0x1e), u16(3), u8(5));
  const range = [0, 9, 0, 3];
  const wide = text => Buffer.from(`${text}\0`, 'utf16le');
  const lines = [[322, 1000], [324, 4], [325, X.list(8, 0, 0, 1000, 1000, 1000, -0x80000000, 500, 1000, 5, 5)], [326, X.list(2, 0xa604, 0xa702, 1, 0x6000, 0x8000)]];
  const text = X.boxText('on\nit', [[0, 0], [1, 0], [5, 0]]);
  text.writeUInt16LE(2, 6);
  const shapes = X.drawing(
    [
      {type: 13, id: 1030, anchor, object: X.object(30, 1), props: [[4, 50 * 65536], [327, 9000], [384, 7], [387, 255], [449, 9999], [461, 2], [463, X.list(4, 3, 1)], [575, 0x20002]], text},
      {type: 34, id: 1031, flags: 0xb40, anchor, object: X.object(1, 2), props: [[464, 1], [462, 3]]},
      {type: 0, id: 1032, anchor, object: X.object(9, 3), props: [...lines, [342, X.list(8, 0x01402001, 0x30002)], [384, 1], [391, wide('10%')], [896, wide('Free')]]},
      {
        children: [
          {type: 202, child: [0, 0, 50, 100], flags: 0xa02, object: X.object(6, 5), props: [[191, 0x80008]], text},
          {children: [{type: 1, child: [2, 2, 5, 5], flags: 0xa02, object: X.object(2, 7)}], box: [0, 0, 9, 9], child: [50, 0, 100, 100], flags: 0x203, object: X.object(0, 6)},
        ],
        box: [0, 0, 100, 100],
        anchor,
        props: [[4, 90 * 65536]],
        object: X.object(0, 4),
      },
      {type: 136, anchor, object: X.object(30, 8), props: [[192, wide('Big')]]},
    ],
    [{line: 1031, from: [1030, 3], to: [1032, 2]}]
  );
  const records = [
    X.number(0, 0, 5),
    X.label(1, 1, 'text'),
    record(0xe9, u16(9, 1), u32(20), u32(12), u16(2, 1, 1, 24), Buffer.alloc(8)),
    X.drawing([
      {props: [[4, 9 * 65536], [256, 9999], [260, 1], [897, Buffer.from('what\0', 'utf16le')]], anchor, object: X.object(8, 1)},
      {type: 1, anchor, object: X.object(2, 2)},
      comment,
      {props: [[260, 2]], anchor, object: X.object(8, 4, {more: [u16(9, 4), u32(0)]})},
    ]),
    record(0x1c, u16(1, 1, 2, 3), X.text16('Ana'), u8(0)),
    record(0x1b0, u16(2, 2, ...range), u16(2, ...range, 5, 9, 5, 9)),
    record(0x1b1, u8(1, 1), u16(reference.length, 3), look, reference, u8(0x1e), u16(9)),
    record(0x1b1, u8(2, 0), u16(reference.length, 0), look, reference),
    future(0x87b, u32(0), u16(1, 0), u8(1, 0), u16(3), u8(3, 1), u32(look.length), look, u8(16), Buffer.alloc(16)),
    record(0x879, u16(0x879, 1, ...range), u16(4, 5), u16(...range), u16(1, ...range)),
    rule12(3, u16(0), u8(0, 2, 2, 1), limit(2), f64(0), limit(5), f64(1), f64(0), rgb, f64(1), rgb),
    rule12(4, u16(0), u8(0, 2, 10, 90), rgb, limit(2), limit(3)),
    rule12(5, u16(4), u8(0, 3), u16(10)),
    rule12(6, u16(0), u8(0, 3, 3, 0), ...[4, 5, 5].map(kind => cat(limit(kind), kind === 4 ? f64(1) : u8(), u8(1), u32(0)))),
    record(0x1be, u32(0xc0003), ...['t', 'u', 'v', 'w'].map(X.text16), u16(reference.length, 0), reference, u16(0, 0), u16(2, ...range, 4, 5, 7, 7)),
    record(0x9d, u16(4)),
    record(0x9e, u16(0, 5), u8(4, 4), f64(3), u8(6, 2), u32(0), u8(2, 0, 0, 0), X.characters('a*')),
    record(0x87e, u16(0x87e, 1, ...range), u16(1), u32(0, 0, 0, 1, 1), u16(8), u32(0, 0xffffffff), Buffer.alloc(16)),
    future(0x87f, u8(6, 2), u32(0), u8(3, 0, 0, 0), X.characters('two')),
    future(0x87f, u16(2020, 5), u32(17), u16(0, 0, 0, 0), u32(0, 1)),
    record(0xae, u16(1, 0, 0, 0)),
    record(0xaf, u16(1), u8(1, 0, 4, 2, 3), X.characters('Best'), X.text16('Ana'), X.text16('ok'), u16(1, 2), X.text16('7.5'), u16(0)),
    future(0x868, u16(2), u8(0), u32(0), u16(1), u32(0), u16(0), u16(...range), u32(0, 99), X.text16('Mine')),
    future(0x868, u16(3), u8(0), u32(0), u16(1), u32(4), u16(0), u16(...range), u32(255)),
    future(0x895, u16(2), u32(...range), u32(1, 0)),
    future(0x87f, u16(1), u32(...range), u32(0, 0, 3), X.characters('a,b')),
    future(0x89c, Buffer.alloc(16), u16(15, 2, 0, 2, 0), X.text16('ab'), X.text16('cd')),
    record(0x1a, u16(1, 3, 0, 255)),
    record(0x86c, u16(0x86c, 1, 4, 4, 2, 2), u32(0)),
  ];
  const stop = cat(u16(2), u32(255), f64(0), f64(0));
  const gradient = cat(u16(6, 96), u32(0), Buffer.alloc(40), u32(2), stop, stop);
  const xf = X.xf();
  const globals = [X.font('Arial'), xf, future(0x87c, u16(0, 1), u32(0)), future(0x87d, u16(0, 0, 0, 2), u16(13, 20, 3, 0), u32(4), Buffer.alloc(8), gradient), pictures];
  const after = [
    record(0x1ae, u16(1, 0x401)),
    record(0x17, u16(1, 0, 0, 0)),
    record(0x18, u16(0x21), u8(0, 1), u16(11, 0, 1), u8(0, 0, 0, 0, 0, 13), u8(0x3b), u16(0, 0, 9, 0, 3)),
    future(0x896, u32(0), Buffer.alloc(200, 80)),
  ];
  return X.container({Workbook: X.stream({sheets: [{name: 'One', records}, {name: 'Two', records}, {name: 'Shapes', records: [shapes]}], globals, after})});
};

// the charts that LibreOffice does not write
const charts = () => {
  const {u8, u16, u32, f64, cat, record} = X;
  const cells = [0, 1, 2, 3].map(row => X.number(row, 1, row * 10));
  const view = record(0x103a, u16(20, 15, 30, 100, 100, 150, 5));
  const shape = record(0x8a4, u16(0x8a4, 0), Buffer.alloc(8), u32(0, 0x8c0ddd89, 150), Buffer.from('<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:spPr>'.padEnd(150)));
  const frame = C.box(0x1032, u16(0, 2), record(0x1007, Buffer.from('c0c0c0000000ffff00001600', 'hex')), record(0x100a, Buffer.from('ffffff00000000000100000009004d00', 'hex')), shape);
  const trend = C.box(0x1003, u16(1, 1, 0, 0, 1, 0), C.link(0), C.link(1), C.link(2), C.link(3), C.format(0xffff, 1), record(0x104a, u16(1)), record(0x104b, u8(0, 3), f64(0), u8(1, 1), f64(1), f64(1)));
  const error = C.box(0x1003, u16(1, 1, 0, 0, 1, 0), C.link(0), C.link(1), C.link(2), C.link(3), C.format(0xffff, 1), record(0x104a, u16(1)), record(0x105b, u8(3, 1, 1, 1), f64(5), u16(0)));
  const labels = [C.text(1, 'Title', {more: [frame, C.added(25, [2, 0x2f, 1])]}), C.text(4, null, {one: 0, two: 1, flags: 4, place: [90, 50]}), C.text(4, 'own', {two: 0xffff, flags: 0x1004})];
  const caches = [record(0x1065, u16(1)), X.number(0, 0, 5), X.number(1, 0, 6), record(0x1065, u16(2)), X.label(0, 0, 'a')];
  const dates = record(0x1062, u16(1, 40000, 2, 1, 1, 0, 0, 30000, 0x10));
  const added = [C.added(4, [2, 0x2e, 1], [4, 0x51, 3]), C.added(1, [3, 0x55, 1024], [3, 0x56, 4], [3, 0, 2])];
  const list = [C.series(0, {looks: [record(0x100b, u16(20)), record(0x1009, u32(0, 0), u16(3, 1, 8, 9), u32(100))]}), trend, error, C.series(1, {bubbles: true})];
  const kinds = [
    {groups: [C.group(0x1017, u16(-20, 150, 6), view)], axes: [C.categories(dates, added[0]), C.values({flags: 0x23, max: 3}, added[1]), C.depth()]},
    {groups: [C.group(0x1018, u16(1), record(0x101c, u16(1)), record(0x1007, u32(9), u16(0, 0, 0, 9)))]},
    {groups: [C.group(0x1061, cat(u8(2, 0), u16(3, 0, 0, 0, 75, 100), f64(0), u16(0))), C.group(0x1019, u16(90, 40, 2))], axes: []},
    {groups: [C.group(0x101b, u16(80, 1, 1))], axes: [C.values(), C.values()]},
    {groups: [C.group(0x103f, u16(1), view)], axes: [C.categories(), C.values(), C.depth()]},
  ].map(kind => C.chart({list, more: [frame, ...labels], after: caches, ...kind}));
  const old = record(0x5d, u32(1), u16(5, 7, 0x614, 1, 0, 2, 0, 5, 0, 12, 0, 0), Buffer.alloc(8));
  const sheets = [{name: 'One', records: [...cells, X.drawing(kinds.map((kind, i) => C.shape(kind, {id: i + 1})))]}, {name: 'Two', kind: 2, bof: 0x20, records: kinds[0]}];
  const older = [{name: 'Old', records: [old, X.BOF(0x20, 0x500), ...kinds[1], X.EOF]}];
  return [
    X.container({Workbook: X.stream({sheets, globals: [X.font('Arial'), X.xf(), ...C.LINKS]})}),
    X.container({Book: X.stream({version: 0x500, sheets: older, globals: [record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, 1, 65)), record(0xe0, u16(0, 0, 1, 0x20), Buffer.alloc(8))]})}),
  ];
};

// All the parts must be XML that a strict program reads, those that oxcel only keeps too
const check = async bytes => {
  const {files} = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(files).filter(part => /\.(xml|rels|vml)$/.test(part))) {
    const parser = new SaxesParser({xmlns: true});
    parser.on('error', error => {
      throw new Error(`${name}: ${error.message}`);
    });
    parser.write(await files[name].async('string')).close();
  }
};

// where the records are, if the stream is in one piece as in these files
const recordsOf = bytes => {
  const list = [];
  const start = bytes.indexOf(Buffer.from('09081000', 'hex'), 512);
  for (let at = start; start > 0 && at + 4 <= bytes.length; at += 4 + bytes.readUInt16LE(at + 2)) {
    if (!bytes.readUInt32LE(at)) break;
    list.push(at);
  }
  return list;
};

const NUMBERS = [0, 1, 2, 3, 4, 7, 8, 255, 256, 0x3fff, 0x4000, 0x7fff, 0x8000, 0xfffe, 0xffff];

const damage = (bytes, records, next) => {
  const copy = Buffer.from(bytes);
  const pick = list => list[Math.floor(next() * list.length)];
  const starts = records.length ? records : [Math.min(512, copy.length - 16)];
  const kind = next();
  if (kind < 0.08) return copy.subarray(0, Math.floor(next() * copy.length));
  for (let i = 0; i <= next() * 4; i++) {
    const at = pick(starts);
    const length = Math.min(copy.readUInt16LE(at + 2), copy.length - at - 6);
    const inside = at + 4 + Math.floor(next() * Math.max(length, 1));
    switch (Math.floor(next() * 9)) {
      case 0:
        copy[Math.floor(next() * copy.length)] = Math.floor(next() * 256);
        break;
      case 1:
        // the container: the head, or a number in one of its tables
        copy.writeUInt32LE(pick([...NUMBERS, 0xffffffff, 0xfffffffe, 0x7fffffff]), 4 * Math.floor(next() * (next() < 0.5 ? 128 : copy.length / 4 - 1)));
        break;
      case 2:
        copy.writeUInt16LE(pick([...NUMBERS, length + 1, Math.max(0, length - 1)]), at + 2);
        break;
      case 3:
        copy.writeUInt16LE(copy.readUInt16LE(pick(starts)), at);
        break;
      case 4:
      case 5:
        copy.writeUInt16LE(pick(NUMBERS), Math.min(inside, copy.length - 2));
        break;
      case 6: {
        // one record over another
        const other = pick(starts);
        copy.copy(copy, at, other, other + 4 + copy.readUInt16LE(other + 2));
        break;
      }
      default:
        copy[inside] = Math.floor(next() * 256);
    }
  }
  return copy;
};

// `more` is for what is around the cells
const basesOf = (files, more) =>
  [fs.readFileSync(FILE), own(), ...[...files].sort().map(name => fs.readFileSync(name)), ...(more ? MORE.map(name => fs.readFileSync(path.join(FOLDER, name))).concat(around(), around(), around(), ...charts()) : [])].map(bytes => ({bytes, records: recordsOf(bytes)}));

const fuzz = async (first, count, files = [], more = false) => {
  const bases = basesOf(files, more);
  // one that does not open before it is damaged tests nothing
  for (const {bytes} of bases) await new ExcelJS.Workbook().xlsx.load(bytes);
  const result = {workbooks: 0, errors: 0, others: 0, bad: [], slowest: 0};
  for (let seed = first; seed < first + count; seed++) {
    const next = random(seed);
    const {bytes, records} = bases[Math.floor(next() * bases.length)];
    const broken = damage(bytes, records, next);
    // without its first bytes it is no .xls any more, and goes the way of an .xlsx
    if (!isXls(broken)) {
      result.others++;
      continue;
    }
    if (process.env.FUZZ_TRACE) fs.writeSync(2, `${seed}\n`);
    const start = Date.now();
    let step = 'read';
    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(broken);
      step = 'look';
      workbook.worksheets.forEach(sheet => sheet.eachRow(row => row.eachCell({includeEmpty: true}, cell => [cell.value, cell.formula, cell.style, cell.note])));
      step = 'save';
      const saved = await workbook.xlsx.writeBuffer({macros: true});
      step = 'check';
      await check(saved);
      step = 'open';
      await new ExcelJS.Workbook().xlsx.load(saved);
      result.workbooks++;
    } catch (error) {
      // only the first step may refuse the file, in words for a person
      const isClear = step === 'read' && /^The (\.xls )?file /.test(error.message);
      if (!isClear || /panic/.test(error.message)) result.bad.push({seed, step, message: error.stack || error.message});
      result.errors++;
    }
    const time = Date.now() - start;
    if (time > result.slowest) Object.assign(result, {slowest: time, slowestSeed: seed});
    if (time > SLOW_MS) result.bad.push({seed, step, message: `${time} ms`});
  }
  return result;
};

module.exports = Object.assign(fuzz, {basesOf, damage});

if (require.main === module) {
  process.env.OXCEL_MAX_UNPACKED_MB = process.env.OXCEL_MAX_UNPACKED_MB || MAX_MB;
  const [first = 1, count = 1000, ...files] = process.argv.slice(2);
  fuzz(+first, +count, files, true).then(({workbooks, errors, others, bad, slowest, slowestSeed}) => {
    bad.slice(0, 12).forEach(({seed, step, message}) => console.log(`${seed} ${step}: ${message}`));
    const memory = Math.round(process.resourceUsage().maxRSS / 1024);
    console.log(`${workbooks} workbooks, ${errors} errors, ${others} are no .xls any more, ${bad.length} bad. Slowest ${slowest} ms (seed ${slowestSeed}), at most ${memory} MB`);
    process.exit(bad.length ? 1 : 0);
  });
}
