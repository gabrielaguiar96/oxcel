/* eslint-disable no-console, node/no-unsupported-features/es-builtins */
// Is a commit slower than another one? Fails if it is:
//   node bench/speed.js base head [node|bun] [results.json]
// base and head are commits, or folders that already have a binary. Both run the cases of this
// folder, one process at a time, and change who goes first.
// On Linux, BENCH_PREFIX="taskset -c 1" keeps it on one core.
const {execFileSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const cases = Object.keys(require('./cases'));
const many = Object.keys(require('./many'));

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

const file = name => path.join(work, `${name}.xlsx`);
const sum = list => list.reduce((a, b) => a + b, 0);

// The steps of one process, in milliseconds
const steps = ({load, call, write, read, save, cpu}) => {
  // the first call has the time to load the library
  if (call) return {first: load[0] + call[0], warm: median(call.slice(1)), cpu: cpu[0]};
  if (write.length === 1) return {first: sum([...load, ...write, ...read, ...save]), cpu: cpu[0]};
  return {write: sum(write), read: sum(read), save: sum(save), cpu: cpu[0]};
};

// How much slower head is: 0.1 is 10%. Each process of head is next to one of base, so a machine that
// gets slower for a while changes both
const compare = runs => {
  const [bases, heads] = ['base', 'head'].map(side => runs.map(run => steps(run[side])));
  return Object.keys(bases[0]).map(step => ({
    step,
    time: median(bases.map(times => times[step])),
    slower: median(heads.map((times, k) => times[step] / bases[k][step])) - 1,
  }));
};

const LIMIT = 0.1;
const slowSteps = (samples, print = () => {}) =>
  Object.keys(samples).flatMap(name =>
    compare(samples[name])
      .map(row => ({name, ...row}))
      .filter(row => {
        print(row);
        return row.slower > LIMIT;
      })
  );

const main = () => {
  const [base, head, runtime = 'node', output] = process.argv.slice(2);
  const {SPEED_CASES, SPEED_PAIRS = 10} = process.env;
  work = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-speed-'));
  const names = SPEED_CASES ? SPEED_CASES.split(',') : [...cases, ...many, 'small'];
  const sides = {base: checkout(base), head: checkout(head)};
  const one = (side, name, laps, env) => {
    const args = [...prefix, runtime, path.join(__dirname, 'speed-one.js'), sides[side], name, file(name), laps].map(String);
    const options = {env: {...process.env, NODE_ENV: 'production', ...env}, stdio: ['ignore', 'pipe', 'inherit']};
    return execFileSync(args[0], args.slice(1), options).toString();
  };
  const line = ({name, step, time, slower}) =>
    `${runtime} ${name.padEnd(15)}${step.padEnd(6)}${time.toFixed(1).padStart(8)} ms ${(slower * 100).toFixed(1).padStart(6)}%`;
  const print = row => console.log(line(row));
  const pair = (name, k) => {
    const laps = {small: 1}[name] || (cases.includes(name) ? 5 : 3);
    const order = k % 2 ? ['head', 'base'] : ['base', 'head'];
    return Object.fromEntries(order.map(side => [side, JSON.parse(one(side, name, laps))]));
  };
  // all the cases in each round, so that a slow minute of the machine is not of one case
  const measure = (list, pairs) => {
    const samples = Object.fromEntries(list.map(name => [name, []]));
    for (let k = 0; k < pairs; k++) list.forEach(name => samples[name].push(pair(name, k)));
    return samples;
  };

  // the original code writes the files to read, the same for both
  names.forEach(name => one('base', name, 0, {OXCEL_ENGINE: 'legacy'}));
  const samples = measure(names, +SPEED_PAIRS);
  const slow = slowSteps(samples, print);
  // by chance, one step of so many can look slower. Not two times
  const again = slow.length ? measure([...new Set(slow.map(({name}) => name))], 2 * SPEED_PAIRS) : {};
  if (slow.length) console.log('\nThe slower ones again:');
  const slower = slowSteps(again, print).filter(({name, step}) => slow.some(row => row.name === name && row.step === step));
  if (output) {
    const cpu = os.cpus()[0].model.trim();
    fs.writeFileSync(output, JSON.stringify({base, head, runtime, cpu, samples, again}));
  }
  slower.forEach(row => console.log(`SLOWER ${line(row)}`));
  if (slower.length) process.exitCode = 1;
};

if (require.main === module) main();
module.exports = {steps, compare, slowSteps};
