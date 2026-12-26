// One process: node bench/one.js exceljs|oxcel case laps. The result is a line of JSON.
// With 0 laps it only makes what the case needs
const cases = require('./cases');

const [lib, name, laps] = process.argv.slice(2);
const ExcelJS = lib === 'oxcel' ? require('..') : require('exceljs');

const {before, prepare, run} = cases[name];
const median = list => list.sort((a, b) => a - b)[list.length >> 1];

(async () => {
  if (lib === 'oxcel' && require('../lib/engine').engine.name !== 'rust') throw new Error('no binary for this system');
  if (laps === '0') return before && before(ExcelJS);
  const input = await prepare();
  const times = [];
  let output;
  let peak;
  for (let i = 0; i <= laps; i++) {
    const start = process.hrtime.bigint();
    output = await run(ExcelJS, input);
    times.push(Number(process.hrtime.bigint() - start) / 1e6);
    // of one call: with more of them, it depends on when the garbage collector runs
    if (!i) peak = process.resourceUsage().maxRSS / 1024;
  }
  const [first, ...others] = times;
  console.log(JSON.stringify({first, warm: median(others), peak, bytes: output && output.byteLength}));
  return undefined;
})().catch(error => {
  console.error(error);
  process.exit(1);
});
