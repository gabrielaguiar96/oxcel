/* eslint-disable node/no-unsupported-features/es-builtins */
// Compares oxcel with the exceljs of npm and with other libraries:
//   npm install && npm run build:native && npm install --prefix bench
//   node bench/run.js [rounds] [laps] [runtimes] [libraries] > results.json
// Each round starts a new process for each measure, one at a time, and changes who goes first.
// On Linux, BENCH_PREFIX="taskset -c 3" keeps it on one core.
const {execFileSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {hucre} = require('./others');
// the ones that the other libraries have too
const cases = Object.keys(require('./cases')).filter(name => hucre[name]);

const [rounds = 7, laps = 4, runtimes = 'node', libraries = 'exceljs,oxcel'] = process.argv.slice(2);
const libs = libraries.split(',');
const prefix = (process.env.BENCH_PREFIX || '').split(' ').filter(Boolean);
// documonster checks its own files outside of production
const env = {...process.env, NODE_ENV: 'production'};
const median = list => list.sort((a, b) => a - b)[list.length >> 1];
const versionOf = lib => {
  const folder = lib === 'oxcel' ? '..' : `node_modules/${lib}`;
  return JSON.parse(fs.readFileSync(path.join(__dirname, folder, 'package.json'))).version;
};

const results = [];
runtimes.split(',').forEach(runtime => {
  const version = execFileSync(runtime, ['--version']).toString().trim();
  cases.forEach(name => {
    const runs = Object.fromEntries(libs.map(lib => [lib, []]));
    execFileSync(runtime, [path.join(__dirname, 'one.js'), 'exceljs', name, '0']);
    for (let k = 0; k < rounds; k++) {
      const first = k % libs.length;
      [...libs.slice(first), ...libs.slice(0, first)].forEach(lib => {
        const [file, ...args] = [...prefix, runtime, path.join(__dirname, 'one.js'), lib, name, laps];
        runs[lib].push(JSON.parse(execFileSync(file, args.map(String), {env, stdio: ['ignore', 'pipe', 'inherit']})));
      });
    }
    const of = lib => ({
      ...Object.fromEntries(
        ['first', 'warm', 'base', 'peak', 'bytes'].map(key => [key, Math.round(median(runs[lib].map(run => run[key] || 0)))])
      ),
      range: [Math.min, Math.max].map(pick => Math.round(pick(...runs[lib].map(run => run.warm)))),
    });
    const row = {runtime: path.basename(runtime), version, case: name, ...Object.fromEntries(libs.map(lib => [lib, of(lib)]))};
    results.push(row);
    libs.forEach(lib => console.error(row.runtime, name.padEnd(8), lib.padEnd(11), JSON.stringify(row[lib])));
  });
});
const system = `${process.platform} ${process.arch}, ${os.cpus()[0].model.trim()}`;
const versions = Object.fromEntries(libs.map(lib => [lib, versionOf(lib)]));
const date = new Date().toISOString().slice(0, 10);
console.log(JSON.stringify({date, system, prefix: prefix.join(' '), rounds: +rounds, laps: +laps, versions, results}, null, 2));
