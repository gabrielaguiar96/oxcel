/* eslint-disable no-console, node/no-unsupported-features/es-builtins */
// Is a commit slower than another one? Fails if it is:
//   node bench/speed.js base head [node|bun] [results.json] [--release]
// base and head are commits, or folders that already have a binary. Both run the cases of this
// folder, one process at a time, and change who goes first.
// --release is for the last release against the next one: more rounds find smaller losses.
// On Linux, BENCH_PREFIX="taskset -c 1" keeps it on one core.
const {execFileSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const cases = Object.keys(require('./cases'));
// each of these in three programs (speed-one.js)
const many = Object.keys(require('./many')).flatMap(name => [`${name}-write`, `${name}-read`, name]);
const edits = Object.keys(require('./edits'));

const root = path.join(__dirname, '..');
const prefix = (process.env.BENCH_PREFIX || '').split(' ').filter(Boolean);

let work;
const git = (...args) => execFileSync('git', args, {cwd: root, maxBuffer: 1e9});
const binaries = {};

// The folder of a commit, with its binary. Two commits with the same Rust code have the same one
const checkout = ref => {
  if (fs.existsSync(ref)) return path.resolve(ref);
  const commit = git('rev-parse', '--short', `${ref}^{commit}`).toString().trim();
  const folder = path.join(work, commit);
  if (fs.existsSync(folder)) return folder;
  fs.mkdirSync(folder);
  execFileSync('tar', ['x', '-C', folder], {input: git('archive', commit)});
  const dependencies = from => JSON.stringify(JSON.parse(fs.readFileSync(path.join(from, 'package.json'))).dependencies);
  if (dependencies(folder) === dependencies(root)) {
    fs.symlinkSync(path.join(root, 'node_modules'), path.join(folder, 'node_modules'));
  } else {
    execFileSync('npm', ['install', '--omit=dev', '--ignore-scripts', '--no-audit', '--no-fund'], {cwd: folder, stdio: 'inherit'});
  }
  const code = git('rev-parse', `${commit}:native`).toString().trim();
  if (binaries[code]) {
    fs.copyFileSync(binaries[code], path.join(folder, 'native', path.basename(binaries[code])));
  } else {
    const env = {...process.env, CARGO_TARGET_DIR: path.join(work, 'target')};
    const library = {darwin: 'liboxcel.dylib', win32: 'oxcel.dll'}[process.platform] || 'liboxcel.so';
    execFileSync('cargo', ['build', '--release'], {cwd: path.join(folder, 'native'), env, stdio: 'inherit'});
    const platform = require('../lib/engine/platform')();
    binaries[code] = path.join(folder, 'native', `oxcel.${platform}.node`);
    fs.copyFileSync(path.join(work, 'target/release', library), binaries[code]);
  }
  return folder;
};

const median = list => {
  const sorted = [...list].sort((a, b) => a - b);
  return (sorted[(sorted.length - 1) >> 1] + sorted[sorted.length >> 1]) / 2;
};

// Less of the ones that take long, and still one after the 5 that warm the code
const LAPS = {small: 1, generate: 8, export: 8, read: 8, merges: 6, manyNames: 6};

const file = name => path.join(work, `${name}.xlsx`);
const sum = list => list.reduce((a, b) => a + b, 0);

const mean = list => sum(list) / list.length;

// The times of one process, in milliseconds. The engine compiles the code while it runs, and a part of
// the library can load in the first call. So a loss is one of these two:
// - a program that loads the library and makes 1, 2, 3 or all the laps takes longer. cpu is the time of
//   the cores for all of it, that goes up and down less
// - a step is slower after 5 laps, when the code is warm
// The laps 2 and 3 are printed, but alone they are only the moment when the engine compiles.
const steps = ({load, cpu, ...calls}) => {
  const times = Object.entries(calls);
  const laps = times[0][1].length;
  const program = count => load[0] + sum(times.map(([, list]) => sum(list.slice(0, count))));
  const part = (label, from, to) =>
    laps > from ? times.map(([step, list]) => [`${step} ${label}`, mean(list.slice(from, to))]) : [];
  return Object.fromEntries([
    ...[1, 2, 3].filter(count => count < laps).map(count => [`load+${count}`, program(count)]),
    [`load+${laps}`, program(laps)],
    ['cpu', cpu[0]],
    ...part('warm', 5),
    ...part('2-3', 1, 3),
  ]);
};
const isLoss = step => !step.endsWith(' 2-3');

// A time is slower if the middle pair is over the limit, and head loses in this many of the pairs. What
// looks slower is measured again, with more pairs: of so many steps, some look slower by chance, but
// not two times. The numbers come from the same commit on both sides, on 4 machines of GitHub with
// Node and 4 with Bun: about 1 in 100 runs without a change fails. Bun goes up and down more, so it
// finds less of the small losses. These machines do not count instructions: all is time.
const RULES = {
  pull: [{limit: 0.03, pairs: 8, lost: 7}, {limit: 0.03, pairs: 30, lost: 22}],
  release: [{limit: 0.01, pairs: 10, lost: 7}, {limit: 0.01, pairs: 40, lost: 30}],
};

// How much slower head is: 0.1 is 10%. Each process of head is next to one of base, so a machine that
// gets slower for a while changes both
const compare = (samples, {limit, lost}) =>
  Object.entries(samples).flatMap(([name, runs]) => {
    const [bases, heads] = ['base', 'head'].map(side => runs.map(run => steps(run[side])));
    return Object.keys(bases[0]).map(step => {
      const changes = heads.map((times, k) => times[step] / bases[k][step] - 1);
      const row = {name, step, time: median(bases.map(times => times[step])), change: median(changes)};
      row.lost = changes.filter(change => change > 0).length;
      return {...row, slower: isLoss(step) && row.change > limit && row.lost >= lost};
    });
  });

const main = () => {
  const [base, head, runtime = 'node', output] = process.argv.slice(2).filter(arg => arg !== '--release');
  const release = process.argv.includes('--release');
  const [quick, sure] = RULES[release ? 'release' : 'pull'];
  const {SPEED_CASES} = process.env;
  work = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-speed-'));
  const caseOf = program => program.split('-')[0];
  const all = [...cases, ...many, ...edits, 'small'];
  const names = SPEED_CASES ? all.filter(program => SPEED_CASES.split(',').includes(caseOf(program))) : all;
  const sides = {base: checkout(base), head: checkout(head)};
  const one = (side, name, laps) => {
    const args = [...prefix, runtime, path.join(__dirname, 'speed-one.js'), sides[side], name, file(caseOf(name)), laps].map(String);
    const options = {env: {...process.env, NODE_ENV: 'production'}, stdio: ['ignore', 'pipe', 'inherit']};
    return execFileSync(args[0], args.slice(1), options).toString();
  };
  const pair = (name, k) => {
    // a pull request has less time, and the programs that only read or only write are many
    const laps = LAPS[caseOf(name)] || (name.includes('-') && !release ? 7 : 10);
    const order = k % 2 ? ['head', 'base'] : ['base', 'head'];
    return Object.fromEntries(order.map(side => [side, JSON.parse(one(side, name, laps))]));
  };
  // all the cases in each round, so that a slow minute of the machine is not of one case
  const measure = (list, rule) => {
    const samples = Object.fromEntries(list.map(name => [name, []]));
    for (let k = 0; k < rule.pairs; k++) list.forEach(name => samples[name].push(pair(name, k)));
    const rows = compare(samples, rule);
    rows.forEach(({name, step, time, change, lost, slower}) =>
      console.log(
        `${runtime} ${name.padEnd(21)}${step.padEnd(11)}${time.toFixed(1).padStart(8)} ms`,
        `${(change * 100).toFixed(1).padStart(6)}%  slower in ${lost} of ${rule.pairs}${slower ? '  <--' : ''}`
      )
    );
    return {samples, slow: rows.filter(row => row.slower)};
  };

  // base writes the files to read, and both read the same ones
  new Set(names.map(caseOf)).forEach(name => one('base', name, 0));
  const results = [measure(names, quick)];
  const {slow} = results[0];
  let slower = [];
  if (slow.length) {
    console.log('\nThe slower ones again:');
    results.push(measure([...new Set(slow.map(({name}) => name))], sure));
    slower = results[1].slow.filter(({name, step}) => slow.some(row => row.name === name && row.step === step));
  }
  if (output) {
    const cpu = os.cpus()[0].model.trim();
    fs.writeFileSync(output, JSON.stringify({base, head, runtime, cpu, results: results.map(({samples}) => samples)}));
  }
  slower.forEach(({name, step, change}) => console.log(`SLOWER: ${runtime} ${name} ${step}, ${(change * 100).toFixed(1)}%`));
  if (!slower.length) console.log('\nNot slower');
  process.exitCode = slower.length ? 1 : 0;
};

if (require.main === module) main();
module.exports = {RULES, compare};
