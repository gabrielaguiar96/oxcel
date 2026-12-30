// Breaks files at random and reads their rows with the native program and with the reader in JavaScript:
//   node scripts/fuzz-rows.js [first seed] [how many] [xlsx|xls]
// The native one must say the same, or refuse the file before its first row. It may read a file that needs too much
// memory in JavaScript. FUZZ_OUT is a folder for the files that are different.
const {spawn} = require('child_process');
const fs = require('fs');
const path = require('path');
const fuzz = require('./fuzz');
const fuzzXls = require('./fuzz-xls');
const native = require('../lib/isolated/native');
const {readRows} = require('../lib/isolated');
const {HEAD, KINDS} = require('../lib/isolated/protocol');

const MB = 1024 * 1024;
const MEMORY = 256;
const AT_ONCE = 4;
const {findReader} = native;

// Why the native program refuses a file, or undefined
const refusalOf = (bytes, {warnings, repeatMerged = true, sheets} = {}) =>
  new Promise((resolve, reject) => {
    const child = spawn(findReader(), [String(MEMORY * MB), String(process.pid)]);
    const pieces = [];
    child.stdout.on('data', piece => pieces.push(piece));
    child.stdin.on('error', () => {});
    child.on('error', reject);
    child.on('close', (code, signal) => {
      const out = Buffer.concat(pieces);
      if (!out.length) resolve(`nothing: ${signal || code}`);
      else resolve(out[4] === KINDS.REFUSED ? JSON.parse(out.slice(HEAD).toString()) : undefined);
    });
    const request = {repeatsMerged: repeatMerged, onlyOfCells: warnings === 'cells', maxResult: MEMORY * MB, limits: {}, sheets};
    child.stdin.write(native.encodeRequest(native.encodeHead(request, MEMORY * MB), undefined, bytes.length));
    child.stdin.end(bytes);
  });

const textOf = value => {
  if (value instanceof Date) return `date ${value.getTime()}`;
  return typeof value === 'number' ? `number ${Object.is(value, -0) ? '-0' : value}` : value;
};

const see = async (bytes, options) => {
  const seen = [];
  let sheet;
  try {
    for await (const block of readRows(bytes, {...options, values: 'plain', memoryMB: MEMORY, maxProcesses: 2 * AT_ONCE})) {
      if (block.sheet !== sheet) seen.push(JSON.stringify([block.sheet, block.warnings]));
      ({sheet} = block);
      seen.push(`${block.formulasWithoutResult} without a result`);
      block.rows.forEach(({number, values}) => seen.push(`${number} ${JSON.stringify(Array.from(values, textOf))}`));
    }
  } catch ({code, message}) {
    seen.push(`${code} ${message}`);
  }
  // how many blocks there are does not matter
  const counts = seen.filter(text => text.endsWith('without a result'));
  const missing = counts.reduce((sum, text) => sum + parseInt(text, 10), 0);
  return [...seen.filter(text => !counts.includes(text)), `${missing} without a result`];
};

const OPTIONS = [{warnings: 'cells'}, {warnings: 'cells', repeatMerged: false}, {}, {warnings: 'cells', sheets: [1]}];

const run = async (first, count, kind) => {
  const files = fuzz.filesOf();
  const old = fuzzXls.basesOf([], true);
  const result = {same: 0, errors: 0, refused: new Map(), different: []};
  const one = async seed => {
    const next = fuzz.random(seed);
    const isOld = kind ? kind === 'xls' : next() < 0.4;
    let broken;
    if (isOld) {
      const {bytes, records} = old[Math.floor(next() * old.length)];
      broken = fuzzXls.damage(bytes, records, next);
    } else {
      const [, bytes] = files[Math.floor(next() * files.length)];
      broken = next() < 0.1 ? fuzz.breakZip(bytes, next) : await fuzz.breakPart(bytes, next);
    }
    const options = OPTIONS[Math.floor(next() * OPTIONS.length)];
    const why = await refusalOf(broken, options);
    if (why !== undefined) {
      result.refused.set(why, (result.refused.get(why) || 0) + 1);
      return;
    }
    const actual = await see(broken, options);
    native.findReader = () => undefined;
    const reading = see(broken, options);
    native.findReader = findReader;
    const expected = await reading;
    const at = expected.findIndex((text, i) => text !== actual[i]);
    if (at < 0 && actual.length === expected.length) {
      result.same++;
      if (/^OXCEL_/.test(actual[actual.length - 2])) result.errors++;
    } else if (!expected.some(text => text.startsWith('OXCEL_MEMORY'))) {
      const {FUZZ_OUT: folder} = process.env;
      if (folder) fs.writeFileSync(path.join(folder, `${seed}.${isOld ? 'xls' : 'xlsx'}`), broken);
      result.different.push({seed, options, expected: expected[at], actual: actual[at]});
    }
  };
  let seed = first;
  const work = async () => {
    while (seed < first + count) await one(seed++);
  };
  await Promise.all(Array.from({length: AT_ONCE}, work));
  return result;
};

module.exports = {refusalOf};

if (require.main === module) {
  const [first = 1, count = 1000, kind] = process.argv.slice(2);
  run(+first, +count, kind).then(({same, errors, refused, different}) => {
    different.slice(0, +process.env.FUZZ_SHOW || 12).forEach(({seed, options, expected, actual}) => console.log(`${seed} ${JSON.stringify(options)}\n  js     ${String(expected).slice(0, 300)}\n  native ${String(actual).slice(0, 300)}`));
    const list = [...refused].sort(([, a], [, b]) => b - a);
    const total = list.reduce((sum, [, times]) => sum + times, 0);
    console.log(list.slice(0, 5).map(([why, times]) => `${times} ${why}`).join('\n'));
    const strange = list.filter(([why]) => /^nothing|panic/.test(why));
    console.log(`${same} the same (${errors} are errors), ${total} refused, ${strange.length} strange, ${different.length} different`);
    process.exit(different.length || strange.length ? 1 : 0);
  });
}
