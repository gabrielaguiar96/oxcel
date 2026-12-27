/* eslint-disable no-console, node/no-unsupported-features/es-builtins */
// Is a commit slower than another one? Fails if it is:
//   node bench/speed.js base head [node|bun] [results.json] [--release]
// base and head are commits, or folders that already have a binary. Both run the cases of this
// folder, one process at a time, and change who goes first.
// --release is for the last release against the next one: more rounds and laps find smaller losses.
// SPEED_CASES=links,notes measures only these, and SPEED_PART=2/4 the second of 4 parts of the programs.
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
const commitOf = ref => git('rev-parse', `${ref}^{commit}`).toString().trim();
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

// The laps of a pull request, and the least of a release: 5 that warm the code, and 5 warm ones
const LAPS = 10;

const file = name => path.join(work, `${name}.xlsx`);
const sum = list => list.reduce((a, b) => a + b, 0);

const mean = list => sum(list) / list.length;

// The times of one process, in milliseconds. The engine compiles the code while it runs, and a part of
// the library can load in the first call. So a loss is one of these two:
// - a program that loads the library and makes some laps takes longer, for any of these numbers of laps.
//   cpu is the time of the cores for all of it, that goes up and down less
// - a step is slower when the code is warm. JavaScriptCore still compiles in laps 6 to 10, on the same
//   core as the program, so with the 40 laps of --release only the last 20 are warm
// A garbage collection takes longer than a small lap. In 5 warm laps, one that moves from lap 4 to lap 7
// looks like a loss. So with few laps the step must also be behind from lap 3 on (3+), where it was before.
// Some laps before the warm ones are printed, but alone they are only the moment when the engine compiles.
const steps = ({load, cpu, ...calls}) => {
  const times = Object.entries(calls);
  const laps = times[0][1].length;
  // 5 warm laps or more also here
  const isLong = laps >= 25;
  const program = count => load[0] + sum(times.map(([, list]) => sum(list.slice(0, count))));
  const part = (label, from, to) =>
    laps > from ? times.map(([step, list]) => [`${step} ${label}`, mean(list.slice(from, to))]) : [];
  return Object.fromEntries([
    ...(laps > LAPS ? [1, 2, 3, 5, 10, 20] : [1, 2, 3]).filter(count => count < laps).map(count => [`load+${count}`, program(count)]),
    [`load+${laps}`, program(laps)],
    ['cpu', cpu[0]],
    ...part('warm', isLong ? 20 : 5),
    ...(isLong ? part('6-10', 5, 10) : [...part('2-3', 1, 3), ...part('3+', 2)]),
  ]);
};
const isLoss = step => !/ (2-3|3\+|6-10)$/.test(step);

// A time is slower if the middle pair is over the limit, and head loses in this many of the pairs. What
// looks slower is measured again, with more pairs: of so many steps, some look slower by chance, but
// not two times. The numbers come from the same commit on both sides, on 4 machines of GitHub with
// Node and 4 with Bun: about 1 in 100 runs without a change fails. Bun goes up and down more, so it
// finds less of the small losses. These machines do not count instructions: all is time.
const RULES = {
  pull: [{limit: 0.03, pairs: 8, lost: 7}, {limit: 0.03, pairs: 30, lost: 22}],
  release: [{limit: 0.01, pairs: 10, lost: 7}, {limit: 0.01, pairs: 40, lost: 30}],
};

// 0.1.0 does not read page breaks, so it saves a file without them, and that is less work. Only what has
// that in it cannot be compared: to write them, or to read the file, it can
const NO_BREAKS = '93c12f10ad17cee2e5409eae39d735a6fd47ea10';
const isComparable = (name, step) => name !== 'pageBreaks' || !/^(load|cpu|save)/.test(step);

// How much slower head is: 0.1 is 10%. Each process of head is next to one of base, so a machine that
// gets slower for a while changes both
const compare = (samples, {limit, lost}, canCompare = () => true) =>
  Object.entries(samples).flatMap(([name, runs]) => {
    const [bases, heads] = ['base', 'head'].map(side => runs.map(run => steps(run[side])));
    const rows = Object.keys(bases[0]).map(step => {
      const changes = heads.map((times, k) => times[step] / bases[k][step] - 1);
      const row = {name, step, time: median(bases.map(times => times[step])), change: median(changes)};
      row.lost = changes.filter(change => change > 0).length;
      return {...row, other: !canCompare(name, step)};
    });
    // any loss from lap 3 on counts, without the limit: the laps that are not warm yet make it smaller
    const isBehind = step => {
      const all = step.endsWith(' warm') && rows.find(row => row.step === step.replace('warm', '3+'));
      return !all || (all.change > 0 && all.lost >= lost);
    };
    return rows.map(row => ({
      ...row,
      slower: !row.other && isLoss(row.step) && row.change > limit && row.lost >= lost && isBehind(row.step),
    }));
  });

const main = () => {
  const [base, head, runtime = 'node', output] = process.argv.slice(2).filter(arg => arg !== '--release');
  const release = process.argv.includes('--release');
  const [quick, sure] = RULES[release ? 'release' : 'pull'];
  const {SPEED_CASES, SPEED_PART = '1/1'} = process.env;
  const [part, parts] = SPEED_PART.split('/').map(Number);
  work = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-speed-'));
  const caseOf = program => program.split('-')[0];
  const all = [...cases, ...many, ...edits, 'small'];
  const names = all
    .filter(program => !SPEED_CASES || SPEED_CASES.split(',').includes(caseOf(program)))
    .filter((_, i) => i % parts === part - 1);
  const sides = {base: checkout(base), head: checkout(head)};
  const one = (side, name, laps) => {
    const args = [...prefix, runtime, path.join(__dirname, 'speed-one.js'), sides[side], name, file(caseOf(name)), laps].map(String);
    const options = {env: {...process.env, NODE_ENV: 'production'}, stdio: ['ignore', 'pipe', 'inherit']};
    return execFileSync(args[0], args.slice(1), options).toString();
  };
  // a release makes 40, or what fits in 20 seconds if the base takes long
  const long = name => {
    const {load, cpu, ...calls} = JSON.parse(one('base', name, 2));
    return Math.max(LAPS, Math.min(40, Math.floor(20000 / sum(Object.values(calls).map(([, second]) => second)))));
  };
  const lapsOf = {small: 1};
  const pair = (name, k) => {
    const laps = lapsOf[name] || (lapsOf[name] = release ? long(name) : LAPS);
    const order = k % 2 ? ['head', 'base'] : ['base', 'head'];
    return Object.fromEntries(order.map(side => [side, JSON.parse(one(side, name, laps))]));
  };
  // all the cases in each round, so that a slow minute of the machine is not of one case
  const measure = (list, rule) => {
    const samples = Object.fromEntries(list.map(name => [name, []]));
    for (let k = 0; k < rule.pairs; k++) list.forEach(name => samples[name].push(pair(name, k)));
    const rows = compare(samples, rule, losesBreaks ? isComparable : undefined);
    const note = ({slower, other}) => (slower ? '  <--' : (other && '  not comparable: the base loses the page breaks') || '');
    rows.forEach(({name, step, time, change, lost, ...row}) =>
      console.log(
        `${runtime} ${name.padEnd(21)}${step.padEnd(11)}${time.toFixed(1).padStart(8)} ms`,
        `${(change * 100).toFixed(1).padStart(6)}%  slower in ${lost} of ${rule.pairs}${note(row)}`
      )
    );
    return {samples, slow: rows.filter(row => row.slower)};
  };

  // base writes the files to read, and both read the same ones
  new Set(names.map(caseOf)).forEach(name => one('base', name, 0));
  const losesBreaks =
    names.includes('pageBreaks') && !fs.existsSync(base) && commitOf(base) === NO_BREAKS && one('base', 'pageBreaks', 'breaks') === '0\n';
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
module.exports = {RULES, compare, isComparable};
