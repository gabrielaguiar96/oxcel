/* eslint-disable no-console, node/no-unsupported-features/es-builtins */
// Is a commit slower than another one? Fails if it is:
//   node bench/speed.js base head [node|bun] [results.json] [--release]
// base and head are commits, or folders that already have a binary. Both run the cases of this
// folder, one process at a time, and change who goes first.
// --release is for the last release against the next one: more rounds and laps find smaller losses.
// SPEED_CASES=links,notes measures only these, and SPEED_PART=2/4 the second of 4 parts of the programs. With --release
// `read` is in none of them, because it has many files: SPEED_PART=read is only that.
// On Linux, BENCH_PREFIX="taskset -c 1" keeps it on one core.
const {execFileSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');

const cases = Object.keys({...require('./cases'), ...require('./unusual')});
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
  // m: the files are from now, and not from the time of the commit. Both sides have one target folder, and cargo takes
  // the library of the other side if the files are older than it
  execFileSync('tar', ['xm', '-C', folder], {input: git('archive', commit)});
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

// A big file fills the memory, and the lap where the garbage collection comes depends on its size: with files a bit
// smaller or bigger, the same change of `read` was from 6.6% faster to 6.5% slower. So it reads all of these, as
// read@0.7 and so on, and what counts is their mean
const SIZES = {
  pull: [0.7, 0.8, 0.9, 1, 1.1, 1.2],
  release: Array.from({length: 13}, (_, i) => (70 + i * 5) / 100),
};
const nameOf = program => program.split('@')[0];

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
  const warmFrom = isLong ? Math.max(20, laps >> 1) : 5;
  const lap = times[0][1].map((_, k) => sum(times.map(([, list]) => list[k])));
  const program = count => load[0] + sum(times.map(([, list]) => sum(list.slice(0, count))));
  const part = (label, from, to) =>
    laps > from ? times.map(([step, list]) => [`${step} ${label}`, mean(list.slice(from, to))]) : [];
  return Object.fromEntries([
    ...(laps > LAPS ? [1, 2, 3, 5, 10, 20] : [1, 2, 3]).filter(count => count < laps).map(count => [`load+${count}`, program(count)]),
    [`load+${laps}`, program(laps)],
    ['cpu', cpu[0]],
    ...part('warm', warmFrom),
    ...(isLong ? part('6-10', 5, 10) : [...part('2-3', 1, 3), ...part('3+', 2)]),
    ...(isLong ? [['lap warm', mean(lap.slice(warmFrom))]] : []),
  ]);
};
const isLoss = step => !/^lap | (2-3|3\+|6-10)$/.test(step);

// A time is slower if the middle pair is over the limit, and head loses in this many of the pairs. What
// looks slower is measured again, with more pairs: of so many steps, some look slower by chance, but
// not two times. This second time ends for a program when no more pairs could make a loss of it. The numbers come from the same commit on both sides, on 4 machines of GitHub with
// Node and 4 with Bun: about 1 in 100 runs without a change fails. Bun goes up and down more, so it
// finds less of the small losses. These machines do not count instructions: all is time.
// ofSize are the pairs for each of SIZES.
const RULES = {
  pull: [{limit: 0.03, pairs: 8, lost: 7, ofSize: 4}, {limit: 0.03, pairs: 30, lost: 22, ofSize: 15}],
  release: [{limit: 0.01, pairs: 10, lost: 7, ofSize: 5}, {limit: 0.01, pairs: 40, lost: 30, ofSize: 10}],
};

// If a step leaves less garbage, the collection comes later, in another step. That one is then slower in all the
// pairs, and the program is not. So a warm step that lost two times is measured once more, in two ways, with 240 laps,
// or what fits in 20 seconds, but at least 40. A big collection comes only once in about 50 laps of some cases, and
// JavaScriptCore still compiles after lap 40. So only the second half of the laps is warm here. The step is forgiven
// only if the mean of the pairs is not over the limit in any of these:
// - with the memory emptied before each step: the step itself
// - as always: the whole lap, that has the garbage of all its steps
// - as always: the whole program, that has the laps before the warm ones
// All the numbers are printed, also of what is forgiven.
const LAST_LAPS = 240;
const FEWEST_LAST_LAPS = 40;
const isWarm = step => step.endsWith(' warm');

// The same work can also be on the other side of a collection when a program ends. Before a release, load+N or cpu
// that lost two times is measured once more after 13 different amounts of garbage, made before anything else, and
// each moves the small collections. innerLinks-read was 3.3% slower without garbage, and 6.7% faster in the mean of
// all. It is forgiven if this mean is not over the limit. The sizes of `read` move the collections already, so there
// is no other look at it.
const SHIFTS = Array.from({length: 13}, (_, i) => i * 5);
const SHIFT_PAIRS = 5;

// 0.1.0 does not read page breaks, so it saves a file without them, and that is less work. Only what has
// that in it cannot be compared: to write them, or to read the file, it can
const NO_BREAKS = '93c12f10ad17cee2e5409eae39d735a6fd47ea10';
const isComparable = (name, step) => name !== 'pageBreaks' || !/^(load|cpu|save|lap)/.test(step);

// {step: {times of base, changes}}, one of each for each pair
const changesOf = runs => {
  const [bases, heads] = ['base', 'head'].map(side => runs.map(run => steps(run[side])));
  const names = Object.keys(bases[0]);
  return Object.fromEntries(
    names.map(step => {
      const times = bases.map(all => all[step]);
      return [step, {times, changes: heads.map((all, k) => all[step] / times[k] - 1)}];
    })
  );
};

// the sizes of a case as one: in each round, the mean of the change in all of them
const meanOf = sizes =>
  Object.fromEntries(
    Object.keys(sizes[0]).map(step => {
      const inRounds = key => sizes[0][step][key].map((_, k) => mean(sizes.map(size => size[step][key][k])));
      return [step, {times: inRounds('times'), changes: inRounds('changes')}];
    })
  );

const rowsOf = (name, all) =>
  Object.entries(all).map(([step, {times, changes}]) => {
    const lost = changes.filter(change => change > 0).length;
    return {name, step, time: median(times), change: median(changes), mean: mean(changes), lost, pairs: changes.length};
  });

// How much slower head is: 0.1 is 10%. Each process of head is next to one of base, so a machine that
// gets slower for a while changes both. A case with many sizes has fewer pairs of each, and has to lose in the same
// part of them
const compare = (samples, {limit, pairs, lost: most}, canCompare = () => true) =>
  [...new Set(Object.keys(samples).map(nameOf))].flatMap(name => {
    const programs = Object.keys(samples).filter(program => nameOf(program) === name);
    const each = programs.map(program => changesOf(samples[program]));
    const isMean = each.length > 1;
    const rows = rowsOf(name, isMean ? meanOf(each) : each[0]);
    const lost = Math.ceil((most * rows[0].pairs) / pairs);
    // any loss from lap 3 on counts, without the limit: the laps that are not warm yet make it smaller
    const isBehind = step => {
      const all = isWarm(step) && rows.find(row => row.step === step.replace('warm', '3+'));
      return !all || (all.change > 0 && all.lost >= lost);
    };
    const sizes = isMean ? programs.flatMap((program, i) => rowsOf(program, each[i])) : [];
    const judged = rows.map(row => ({...row, sizes: each.length, other: !canCompare(name, row.step)}));
    const isOver = ({other, change, lost: count}) => !other && change > limit && count >= lost;
    return sizes.concat(
      judged.map(row => ({...row, over: isOver(row), slower: isOver(row) && isLoss(row.step) && isBehind(row.step)}))
    );
  });

// The three numbers of the last time for a step: the rows of compare() with the memory emptied, and as always
const lastLook = ({name, step}, emptied, usual, {limit}) => {
  const find = (rows, wanted) => rows.find(row => row.name === name && row.step === wanted);
  const programs = usual.filter(row => row.name === name && row.step.startsWith('load+'));
  const last = [find(emptied, step), find(usual, 'lap warm'), programs[programs.length - 1]];
  // what cannot be compared cannot forgive
  return {last, forgiven: last.every(row => !row.other && row.mean <= limit)};
};

// The changes of a step after each of SHIFTS. runs: for each of them, its pairs
const shiftedLook = (runs, step, {limit}) => {
  const shifts = runs.map(pairs => median(changesOf(pairs)[step].changes));
  const over = shifts.filter(change => change > limit).length;
  return {shifts, over, change: mean(shifts), forgiven: mean(shifts) <= limit};
};

// Can the pairs that are left not make a loss of this step any more? A loss needs `lost` of all the pairs, and a middle
// one over the limit. So when head won too many of them, or half are inside the limit, more pairs change nothing: the
// answer is the one that all of them would give. changes: those of the pairs so far, of `rounds` in the end
const cannotLose = (changes, rounds, {limit, pairs, lost: most}) => {
  const lost = Math.ceil((most * rounds) / pairs);
  const won = changes.filter(change => !(change > 0)).length;
  const inside = changes.filter(change => !(change > limit)).length;
  return won > rounds - lost || inside * 2 > rounds;
};

const meanNote = sizes => (sizes > 1 ? `  mean of ${sizes} sizes` : '');

const main = () => {
  const [base, head, runtime = 'node', output] = process.argv.slice(2).filter(arg => arg !== '--release');
  const release = process.argv.includes('--release');
  const mode = release ? 'release' : 'pull';
  const [quick, sure] = RULES[mode];
  const programsOf = name => (name === 'read' ? SIZES[mode].map(size => `${name}@${size}`) : [name]);
  const {SPEED_CASES, SPEED_PART = '1/1'} = process.env;
  const [part, parts] = SPEED_PART.split('/').map(Number);
  work = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-speed-'));
  const caseOf = program => program.split('-')[0];
  const all = [...cases, ...many, ...edits, 'small'];
  const names = all
    .filter(program => !SPEED_CASES || SPEED_CASES.split(',').includes(caseOf(program)))
    .filter(program => !release || SPEED_PART === '1/1' || (program === 'read') === (SPEED_PART === 'read'))
    .filter((_, i) => SPEED_PART === 'read' || i % parts === part - 1);
  if (SPEED_CASES && !names.length) throw new Error(`There is no case ${SPEED_CASES}. Give the name before the "-", as links`);
  const processor = os.cpus()[0].model.trim();
  console.log(`On ${processor}: ${names.join(' ')}`);
  const sides = {base: checkout(base), head: checkout(head)};
  const one = (side, program, laps, {isEmptied, shift = 0} = {}) => {
    const [name, size = 1] = program.split('@');
    const script = path.join(__dirname, 'speed-one.js');
    const flags = isEmptied && runtime === 'node' ? ['--expose-gc'] : [];
    const args = [...prefix, runtime, ...flags, script, sides[side], name, file(caseOf(program)), laps].map(String);
    const env = {...process.env, NODE_ENV: 'production', SIZE: size, EMPTY_MEMORY: isEmptied ? 'yes' : '', SHIFT: shift};
    const options = {env, stdio: ['ignore', 'pipe', 'inherit']};
    return execFileSync(args[0], args.slice(1), options).toString();
  };
  // as many as fit in 20 seconds, if the base takes long
  const fitting = (name, fewest, most) => {
    const {load, cpu, ...calls} = JSON.parse(one('base', name, 2));
    return Math.max(fewest, Math.min(most, Math.floor(20000 / sum(Object.values(calls).map(([, second]) => second)))));
  };
  const lapsOf = {small: 1};
  const usualLaps = program => {
    const name = nameOf(program);
    // all the sizes make the same ones, that is what the biggest has time for
    return lapsOf[name] || (lapsOf[name] = release ? fitting(programsOf(name).pop(), LAPS, 40) : LAPS);
  };
  const lastOf = {};
  const lastLaps = program => {
    const name = nameOf(program);
    return lastOf[name] || (lastOf[name] = fitting(programsOf(name).pop(), FEWEST_LAST_LAPS, LAST_LAPS));
  };
  const pair = (program, k, {lapsFor = usualLaps, ...how}) => {
    const laps = lapsFor(program);
    const order = k % 2 ? ['head', 'base'] : ['base', 'head'];
    return Object.fromEntries(order.map(side => [side, JSON.parse(one(side, program, laps, how))]));
  };
  // all the cases in each round, so that a slow minute of the machine is not of one case.
  // suspects: only these steps can be a loss. A program without one that still can does not run again
  const measure = (list, rule, {suspects, ...how} = {}) => {
    const samples = Object.fromEntries(list.flatMap(programsOf).map(program => [program, []]));
    const roundsOf = name => (programsOf(name).length > 1 ? rule.ofSize : rule.pairs);
    const isOpen = name => {
      if (!suspects || !samples[programsOf(name)[0]].length) return true;
      const each = programsOf(name).map(program => changesOf(samples[program]));
      const soFar = each.length > 1 ? meanOf(each) : each[0];
      return suspects.some(row => row.name === name && !cannotLose(soFar[row.step].changes, roundsOf(name), rule));
    };
    for (let k = 0; k < rule.pairs; k++) {
      const open = list.filter(name => k < roundsOf(name) && isOpen(name));
      open.flatMap(programsOf).forEach(program => samples[program].push(pair(program, k, how)));
    }
    const rows = compare(samples, rule, losesBreaks ? isComparable : undefined);
    // the last time is only for the warm steps
    const isMarked = ({step, slower, over}) => (how.lapsFor ? isWarm(step) && over : slower);
    const note = ({other, sizes, ...row}) =>
      meanNote(sizes) + (isMarked(row) ? '  <--' : (other && '  not comparable: the base loses the page breaks') || '');
    rows.forEach(({name, step, time, change, lost, pairs, ...row}) =>
      console.log(
        `${runtime} ${name.padEnd(21)}${step.padEnd(11)}${time.toFixed(1).padStart(8)} ms`,
        `${(change * 100).toFixed(1).padStart(6)}%  slower in ${lost} of ${pairs}${note({step, ...row})}`
      )
    );
    return {samples, rows, slow: rows.filter(row => row.slower)};
  };

  // base writes the files to read, and both read the same ones
  new Set(names.flatMap(programsOf).map(caseOf)).forEach(program => one('base', program, 0));
  const losesBreaks =
    names.includes('pageBreaks') && !fs.existsSync(base) && commitOf(base) === NO_BREAKS && one('base', 'pageBreaks', 'breaks') === '0\n';
  const results = [measure(names, quick)];
  const {slow} = results[0];
  let slower = [];
  if (slow.length) {
    console.log('\nThe slower ones again:');
    results.push(measure([...new Set(slow.map(({name}) => name))], sure, {suspects: slow}));
    slower = results[1].slow.filter(({name, step}) => slow.some(row => row.name === name && row.step === step));
  }
  const warm = [...new Set(slower.filter(({step}) => isWarm(step)).map(({name}) => name))];
  if (warm.length) {
    console.log(`\nThe warm steps that lost two times, with up to ${LAST_LAPS} laps and the memory emptied before each step:`);
    results.push(measure(warm, sure, {lapsFor: lastLaps, isEmptied: true}));
    console.log('\nAnd the same laps as always:');
    results.push(measure(warm, sure, {lapsFor: lastLaps}));
    slower = slower.map(row => (isWarm(row.step) ? {...row, ...lastLook(row, results[2].rows, results[3].rows, sure)} : row));
  }
  const canShift = ({name, step}) => release && !isWarm(step) && programsOf(name).length === 1;
  const moved = [...new Set(slower.filter(canShift).map(({name}) => name))];
  const shifted = Object.fromEntries(moved.map(name => [name, SHIFTS.map(() => [])]));
  if (moved.length) {
    console.log(`\nThe programs that lost two times, after ${SHIFTS.length} amounts of garbage, ${SHIFT_PAIRS} pairs of each:`);
    for (let k = 0; k < SHIFT_PAIRS; k++) {
      SHIFTS.forEach((shift, i) => moved.forEach(name => shifted[name][i].push(pair(name, k + i, {shift}))));
    }
    slower = slower.map(row => (canShift(row) ? {...row, ...shiftedLook(shifted[row.name], row.step, sure)} : row));
    slower.filter(canShift).forEach(({name, step, shifts}) =>
      console.log(`${runtime} ${name.padEnd(21)}${step.padEnd(11)}`, shifts.map(change => `${(change * 100).toFixed(1)}%`).join('  '))
    );
  }
  if (output) {
    fs.writeFileSync(output, JSON.stringify({base, head, runtime, cpu: processor, results: results.map(({samples}) => samples), shifted}));
  }
  const percent = ({change, lost, pairs}) => `${(change * 100).toFixed(1)}% (${lost} of ${pairs})`;
  const ofMean = row => percent({...row, change: row.mean});
  const lookNote = ({last, shifts, over, change}) => {
    if (last) return `, in many laps with the memory emptied ${ofMean(last[0])}, the whole lap ${ofMean(last[1])}, the program ${ofMean(last[2])}`;
    if (!shifts) return '';
    return `, in the mean of ${shifts.length} amounts of garbage ${(change * 100).toFixed(1)}% (${over} over the limit)`;
  };
  slower.forEach(({name, step, sizes, forgiven, ...look}) => {
    const [first, second] = results.map(({rows}) => rows.find(row => row.name === name && row.step === step));
    const label = forgiven ? 'FORGIVEN, only the garbage collection has moved' : 'SLOWER';
    const note = lookNote(look) + meanNote(sizes);
    console.log(`${label}: ${runtime} ${name} ${step}, ${percent(first)} and then ${percent(second)}${note}`);
  });
  const failed = slower.filter(({forgiven}) => !forgiven);
  if (!failed.length) console.log('\nNot slower');
  process.exitCode = failed.length ? 1 : 0;
};

if (require.main === module) main();
module.exports = {RULES, cannotLose, compare, isComparable, lastLook, shiftedLook};
