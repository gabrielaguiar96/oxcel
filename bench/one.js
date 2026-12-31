// One process: node bench/one.js library case laps. The result is a line of JSON.
// With 0 laps it only makes what the case needs
// SHIFT is how much garbage it makes before anything else. With only one amount, a big garbage collection can come just
// before the first call for one library and in it for another
let junk = 0;
for (let i = 0; i < (process.env.SHIFT || 0) * 4000; i++) junk += [i, i, i, i].length; // eslint-disable-line no-unused-vars
const cases = require('./cases');
const others = require('./others');

const [lib, name, laps] = process.argv.slice(2);
const {before, prepare, run} = cases[name];
const median = list => list.sort((a, b) => a - b)[list.length >> 1];
const memory = () => process.resourceUsage().maxRSS / 1024;

(async () => {
  if (laps === '0') return before && before(require('exceljs'));
  const now = () => Number(process.hrtime.bigint()) / 1e6;
  const begin = now();
  let library;
  if (others[lib]) library = await others[lib].load();
  else library = lib === 'oxcel' ? require('..') : require('exceljs');
  const loading = now() - begin;
  if (lib === 'oxcel' && require('../lib/engine').engine.name !== 'rust') throw new Error('no binary for this system');
  const work = others[lib] ? others[lib][name] : run;
  const input = await prepare();
  // Node, the library and the input
  const base = memory();
  const times = [];
  let output;
  let peak;
  for (let i = 0; i <= laps; i++) {
    const start = now();
    output = await work(library, input);
    times.push(now() - start);
    // of one call: with more of them, it depends on when the garbage collector runs
    if (!i) peak = memory();
  }
  const [first, ...rest] = times;
  // a library can load its parts at once or when it needs them, so the first call has both
  console.log(JSON.stringify({first: loading + first, warm: median(rest), base, peak, bytes: output && output.byteLength}));
  return undefined;
})().catch(error => {
  console.error(error);
  process.exit(1);
});
