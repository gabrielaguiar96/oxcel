// Breaks .xls files at random and reads them:
//   OXCEL_ENGINE=rust node scripts/fuzz-xls.js [first seed] [how many] [more .xls files]
// Each one must give a workbook that can be saved, or an error. Never a panic, never a process that
// ends, and never more than a few seconds. It tells the most memory of the whole process.
const fs = require('fs');
const path = require('path');
const ExcelJS = require('../lib/exceljs.nodejs');
const {isXls} = require('../lib/xls');
const X = require('../spec/oxcel/xls-file');

const FILE = path.join(__dirname, '../spec/oxcel/data/formats.xls');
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

const fuzz = async (first, count, files = []) => {
  const bases = [fs.readFileSync(FILE), own(), ...[...files].sort().map(name => fs.readFileSync(name))].map(bytes => ({bytes, records: recordsOf(bytes)}));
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
      workbook.worksheets.forEach(sheet => sheet.eachRow(row => row.eachCell({includeEmpty: true}, cell => [cell.value, cell.formula, cell.style])));
      step = 'save';
      await workbook.xlsx.writeBuffer();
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

module.exports = fuzz;

if (require.main === module) {
  process.env.OXCEL_MAX_UNPACKED_MB = process.env.OXCEL_MAX_UNPACKED_MB || MAX_MB;
  const [first = 1, count = 1000, ...files] = process.argv.slice(2);
  fuzz(+first, +count, files).then(({workbooks, errors, others, bad, slowest, slowestSeed}) => {
    bad.slice(0, 12).forEach(({seed, step, message}) => console.log(`${seed} ${step}: ${message}`));
    const memory = Math.round(process.resourceUsage().maxRSS / 1024);
    console.log(`${workbooks} workbooks, ${errors} errors, ${others} are no .xls any more, ${bad.length} bad. Slowest ${slowest} ms (seed ${slowestSeed}), at most ${memory} MB`);
    process.exit(bad.length ? 1 : 0);
  });
}
