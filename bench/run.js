/* eslint-disable node/no-unsupported-features/es-builtins */
// Compares oxcel with the exceljs of npm:
//   npm install && npm run build:native && npm install --prefix bench
//   node bench/run.js [rounds] [laps] [runtimes] > results.json
// Each round starts a new process for each measure, one at a time, and changes who goes first.
// On Linux, BENCH_PREFIX="taskset -c 3" keeps it on one core.
const {execFileSync} = require('child_process');
const os = require('os');
const path = require('path');
const cases = Object.keys(require('./cases'));

const [rounds = 7, laps = 4, runtimes = 'node'] = process.argv.slice(2);
const prefix = (process.env.BENCH_PREFIX || '').split(' ').filter(Boolean);
const median = list => list.sort((a, b) => a - b)[list.length >> 1];

const results = [];
runtimes.split(',').forEach(runtime => {
  const version = execFileSync(runtime, ['--version']).toString().trim();
  cases.forEach(name => {
    const runs = {exceljs: [], oxcel: []};
    execFileSync(runtime, [path.join(__dirname, 'one.js'), 'exceljs', name, '0']);
    for (let k = 0; k < rounds; k++) {
      const libs = k % 2 ? ['oxcel', 'exceljs'] : ['exceljs', 'oxcel'];
      libs.forEach(lib => {
        const [file, ...args] = [...prefix, runtime, path.join(__dirname, 'one.js'), lib, name, laps];
        runs[lib].push(JSON.parse(execFileSync(file, args.map(String), {stdio: ['ignore', 'pipe', 'inherit']})));
      });
    }
    const of = lib => ({
      ...Object.fromEntries(
        ['first', 'warm', 'peak', 'bytes'].map(key => [key, Math.round(median(runs[lib].map(run => run[key] || 0)))])
      ),
      range: [Math.min, Math.max].map(pick => Math.round(pick(...runs[lib].map(run => run.warm)))),
    });
    const [exceljs, oxcel] = [of('exceljs'), of('oxcel')];
    results.push({runtime: path.basename(runtime), version, case: name, exceljs, oxcel});
    const times = key => `${exceljs[key]} -> ${oxcel[key]} ms (${(exceljs[key] / oxcel[key]).toFixed(1)}x)`;
    console.error(path.basename(runtime), name, times('warm'), 'first', times('first'), `peak ${exceljs.peak} -> ${oxcel.peak} MB`);
  });
});
const system = `${process.platform} ${process.arch}, ${os.cpus()[0].model.trim()}`;
console.log(JSON.stringify({date: new Date().toISOString().slice(0, 10), system, prefix: prefix.join(' '), rounds: +rounds, laps: +laps, results}, null, 2));
