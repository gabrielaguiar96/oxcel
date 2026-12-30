const {RULES, cannotLose, compare, isComparable, lastLook, shiftedLook} = require('../../bench/speed');

// one process: 10 laps where write takes this time in each
const laps = (time, count = 10) => Array(count).fill(time);
const run = (time, count) => ({
  load: [90],
  write: laps(time, count),
  read: laps(150, count),
  save: laps(120, count),
  cpu: [9000],
});
const slower = (list, [rule] = RULES.pull) => {
  const links = list.map(([base, head]) => ({base: run(base), head: run(head)}));
  return compare({links}, rule).filter(row => row.slower);
};
// 8 pairs, with this change in each
const pairs = changes => changes.map(change => [100, 100 + change]);

describe('The speed check of a pull request', () => {
  it('finds the step that is slower, and only that one', () => {
    const [slow, ...others] = slower(pairs([5, 6, 4, 5, 7, 5, 4, 5]));
    expect([slow.name, slow.step, Math.round(slow.change * 100), slow.lost]).to.deep.equal(['links', 'write warm', 5, 8]);
    expect(others).to.deep.equal([]);
  });

  it('does not mind a machine that gets slower for both, or some bad moments', () => {
    expect(slower([100, 200, 150, 300, 100, 200, 150, 300].map((time, k) => [time, time + (k % 2)]))).to.deep.equal([]);
    expect(slower(pairs([300, 200, 100, 0, 0, 0, -1, 1]))).to.deep.equal([]);
  });

  it('does not take steps that go up and down for a loss', () => {
    // the middle is over the limit, but head wins in 3 of the 8
    expect(slower(pairs([20, 20, 10, 10, 10, -10, -20, -20]))).to.deep.equal([]);
  });

  it('does not mind a faster one, or one inside the limit', () => {
    expect(slower(pairs([-50, -51, -49, -50, -50, -50, -50, -50]))).to.deep.equal([]);
    expect(slower(pairs([2, 2, 2, 2, 2, 2, 2, 2]))).to.deep.equal([]);
  });

  it('does not mind a library that loads a part of itself in the first call', () => {
    const early = {...run(100), load: [90], write: [130, ...laps(100).slice(1)]};
    const late = {...run(100), load: [10], write: [210, ...laps(100).slice(1)]};
    const links = Array.from({length: 8}, () => ({base: early, head: late}));
    expect(compare({links}, RULES.pull[0]).filter(row => row.slower)).to.deep.equal([]);
  });

  it('does not mind laps 2 and 3 alone, but finds a program that takes longer because of them', () => {
    const find = (load, second) => {
      const head = {...run(100), load: [load], write: [100, second, second, ...laps(100).slice(3)]};
      const links = Array.from({length: 8}, () => ({base: run(100), head}));
      const rows = compare({links}, RULES.pull[0]);
      expect(rows.find(({step}) => step === 'write 2-3').change).to.be.above(0.3);
      return rows.filter(row => row.slower).map(({step}) => step);
    };
    expect(find(10, 140)).to.deep.equal([]);
    expect(find(90, 180)).to.deep.equal(['load+2', 'load+3', 'load+10']);
  });

  it('finds a step that is slower only when it is warm', () => {
    const head = {...run(100), write: [...laps(100).slice(5), ...laps(110).slice(5)]};
    const links = Array.from({length: 8}, () => ({base: run(100), head}));
    expect(compare({links}, RULES.pull[0]).filter(row => row.slower).map(({step}) => step)).to.deep.equal(['write warm']);
  });

  // The read of images in 8 of the 30 pairs of a pull request. A garbage collection was in lap 3 of the base and
  // in lap 7 of head, and all the laps took the same
  const moved = [
    [[112, 54, 34, 25, 30, 40, 17], [114, 54, 23, 34, 25, 48, 19]],
    [[115, 55, 35, 30, 33, 37, 17], [113, 51, 29, 34, 23, 39, 21]],
    [[113, 47, 30, 34, 34, 30, 26], [114, 51, 22, 33, 28, 41, 29]],
    [[113, 52, 26, 38, 29, 33, 18], [114, 51, 29, 36, 24, 49, 18]],
    [[120, 56, 28, 34, 29, 33, 27], [111, 58, 22, 34, 30, 45, 28]],
    [[111, 52, 27, 38, 32, 38, 18], [112, 53, 30, 30, 35, 41, 24]],
    [[109, 53, 29, 39, 27, 42, 18], [114, 55, 22, 37, 28, 42, 31]],
    [[113, 53, 35, 26, 34, 29, 25], [114, 46, 25, 35, 28, 40, 30]],
  ];

  it('does not take a garbage collection that moves to a warm lap for a loss', () => {
    const only = read => ({load: [90], cpu: [400], read});
    const find = more => {
      const images = moved.map(([base, head]) => ({base: only(base), head: only([...head.slice(0, 5), ...head.slice(5).map(time => time + more)])}));
      return compare({images}, RULES.pull[0]);
    };
    const rows = find(0);
    const warm = rows.find(({step}) => step === 'read warm');
    expect([warm.change > 0.2, warm.lost]).to.deep.equal([true, 8]);
    expect(rows.filter(row => row.slower)).to.deep.equal([]);
    // and it finds the ones that take longer
    expect(find(5).filter(row => row.slower).map(({step}) => step)).to.include('read warm');
  });

  it('finds a small loss of warm laps, that is less than the limit from lap 3 on', () => {
    const head = {...run(100), write: [...laps(100, 5), ...laps(104, 5)]};
    const rows = compare({links: Array.from({length: 8}, () => ({base: run(100), head}))}, RULES.pull[0]);
    expect(rows.find(({step}) => step === 'write 3+').change).to.be.below(0.03);
    expect(rows.filter(row => row.slower).map(({step}) => step)).to.deep.equal(['write warm']);
  });

  describe('measures a warm step that lost two times once more', () => {
    // [read, edit and save] of base and head, in laps 21 to 40
    const runOf = ([read, save]) => ({load: [90], cpu: [900], read: laps(read, 40), save: laps(save, 40)});
    const look = (emptied, usual, {mode = 'pull', name = 'mergeCells', step = 'read warm'} = {}) => {
      const [, rule] = RULES[mode];
      const rowsOf = list => compare({[name]: list.map(([base, head]) => ({base: runOf(base), head: runOf(head)}))}, rule, isComparable);
      return lastLook({name, step}, rowsOf(emptied), rowsOf(usual), rule);
    };
    const same = (base, head) => Array(8).fill([base, head]);

    // mergeCells in a pull request that made save 28% faster, with Bun. save leaves less garbage, and the collection
    // moves to read. The first time on GitHub:
    const first = [
      [[58, 10, 10, 27, 12, 12, 7, 11, 7, 6], [61, 13, 11, 17, 8, 11, 14, 14, 12, 7]],
      [[57, 10, 11, 10, 10, 11, 6, 6, 5, 9], [61, 12, 11, 18, 11, 11, 10, 10, 4, 4]],
      [[62, 10, 11, 10, 22, 10, 9, 10, 4, 7], [63, 10, 11, 26, 8, 10, 11, 10, 13, 12]],
      [[65, 10, 11, 25, 10, 8, 5, 5, 10, 8], [64, 10, 11, 31, 11, 10, 10, 8, 9, 12]],
      [[63, 10, 11, 11, 14, 12, 6, 6, 10, 7], [62, 13, 11, 11, 11, 11, 13, 11, 17, 5]],
      [[66, 11, 11, 11, 13, 9, 6, 7, 18, 5], [65, 10, 11, 10, 10, 8, 12, 10, 8, 5]],
      [[66, 14, 12, 12, 17, 9, 7, 6, 9, 6], [69, 13, 11, 32, 11, 10, 16, 7, 8, 9]],
      [[63, 11, 11, 10, 19, 10, 7, 5, 9, 4], [63, 13, 11, 8, 10, 12, 10, 11, 7, 7]],
    ];
    // and the last one, on a Mac
    const emptied = [
      [[4.5, 18.6], [3.53, 12.7]],
      [[3.01, 13.1], [3.32, 11.3]],
      [[2.82, 12.7], [2.83, 10.0]],
      [[3.02, 13.5], [2.76, 9.9]],
      [[2.86, 12.1], [2.6, 9.3]],
      [[2.77, 12.3], [2.94, 9.8]],
      [[2.63, 11.8], [2.8, 9.8]],
      [[2.6, 11.6], [2.61, 9.4]],
    ];
    const usual = [
      [[2.9, 15.1], [3.17, 13.8]],
      [[2.71, 14.6], [2.89, 11.1]],
      [[2.81, 14.8], [2.8, 12.0]],
      [[2.82, 15.0], [2.92, 13.2]],
      [[3.53, 17.0], [3.61, 14.9]],
      [[3.81, 18.9], [3.52, 15.8]],
      [[3.27, 18.3], [3.55, 15.0]],
      [[3.33, 17.4], [3.44, 15.0]],
    ];

    it('and forgives it if only the garbage collection has moved', () => {
      const only = read => ({load: [90], cpu: [400], read});
      const rows = compare({mergeCells: first.map(([base, head]) => ({base: only(base), head: only(head)}))}, RULES.pull[0]);
      expect(rows.filter(row => row.slower).map(({step}) => step)).to.include('read warm');
      const {forgiven, last} = look(emptied, usual);
      expect(forgiven).to.equal(true);
      // the report has both numbers
      expect(last.map(({step, change}) => [step, Math.round(change * 100)])).to.deep.equal([
        ['read warm', 0],
        ['lap warm', -13],
        ['load+40', -11],
      ]);
    });

    it('but not if the step loses also when the memory is empty, even if the lap wins', () => {
      expect(look(same([10, 20], [10.5, 10]), same([10, 20], [12, 10])).forgiven).to.equal(false);
    });

    it('but not if the whole lap loses, because a step leaves more garbage', () => {
      expect(look(same([10, 20], [10, 20]), same([10, 20], [12, 20])).forgiven).to.equal(false);
    });

    it('with the limit of the mode', () => {
      const two = same([10, 20], [10.2, 20.4]);
      const none = same([10, 20], [10, 20]);
      expect(look(two, none).forgiven).to.equal(true);
      expect(look(none, two).forgiven).to.equal(true);
      expect(look(two, none, {mode: 'release'}).forgiven).to.equal(false);
      expect(look(none, two, {mode: 'release'}).forgiven).to.equal(false);
    });

    it('and looks at the mean of the pairs, and not at how many lost', () => {
      const none = same([10, 20], [10, 20]);
      // 3 of 8 pairs with more garbage: the middle one does not have it
      const some = [...same([10, 20], [13, 20]).slice(0, 3), ...none.slice(0, 5)];
      const {forgiven, last} = look(none, some);
      expect([forgiven, last[1].change, last[1].lost]).to.deep.equal([false, 0, 3]);
      expect(look(some, none).forgiven).to.equal(false);
    });

    it('but not if the program loses before it is warm', () => {
      const none = [10, 20];
      const runs = Array(8).fill({base: runOf(none), head: {...runOf(none), read: [...laps(15, 15), ...laps(10, 25)]}});
      const rows = compare({mergeCells: runs}, RULES.release[1]);
      const {forgiven, last} = lastLook({name: 'mergeCells', step: 'read warm'}, rows, rows, RULES.release[1]);
      expect([forgiven, last.map(({step}) => step), last.map(({mean}) => mean > 0.01)]).to.deep.equal([
        false,
        ['read warm', 'lap warm', 'load+40'],
        [false, false, true],
      ]);
    });

    it('and has enough laps for the big collections, that come once in about 50', () => {
      // a lap of 10 ms, and one of 15 with the collection
      const read = (count, from, every) => laps(10, count).map((time, k) => (k >= from && (k - from) % every === 0 ? 15 : time));
      const lap = (count, base, head) => {
        const only = list => ({load: [90], cpu: [900], read: list});
        const pair = {base: only(read(count, ...base)), head: only(read(count, ...head))};
        const rows = compare({validations: Array(8).fill(pair)}, RULES.release[1]);
        return lastLook({name: 'validations', step: 'read warm'}, rows, rows, RULES.release[1]);
      };
      // the same garbage, 20 laps later: it is in laps 21 to 40 of head only
      expect(lap(40, [4, 50], [30, 50]).forgiven).to.equal(false);
      expect(lap(240, [4, 50], [30, 50]).forgiven).to.equal(true);
      // and more garbage
      expect(lap(240, [4, 50], [4, 10]).forgiven).to.equal(false);
    });

    it('and does not forgive with a lap that cannot be compared', () => {
      const none = same([10, 20], [10, 20]);
      expect(look(none, none, {name: 'pageBreaks'}).forgiven).to.equal(false);
    });

    it('but the whole lap alone is not a loss', () => {
      const rows = compare({links: Array(8).fill({base: runOf([10, 20]), head: runOf([12, 20])})}, RULES.pull[1]);
      expect(rows.find(({step}) => step === 'lap warm')).to.include({over: true, slower: false});
    });
  });

  describe('measures a program that lost two times with garbage before it', () => {
    // the change in percent after each amount of garbage, in 5 pairs. The time of base goes up and down
    const look = (changes, step = 'load+10') => {
      const only = time => ({load: [time], cpu: [time * 11], read: laps(time)});
      const runs = changes.map(change => [100, 104, 98, 101, 99].map(time => ({base: only(time), head: only(time * (1 + change / 100))})));
      return shiftedLook(runs, step, RULES.release[1]);
    };
    // load+20 of innerLinks-read with Node, on two machines of GitHub. The check itself has the first one of the 13
    const innerLinks = [
      [3.3, -4.7, -6.3, -8.4, -8.2, -8.5, -11.1, -11.4, -3, -5.3, -1.7, -10.9, -10.2],
      [-1, -7.9, -5.8, -12.1, -6.6, -11.8, -1.6, -12.2, -2.2, -9, -11.4, -8.3, -2],
    ];
    // a real loss: the read of formulas in warm laps, on a machine of GitHub
    const formulas = [3.6, 7.4, 5.1, 7.7, 2.9, 7.4, 6.5, 7.4, 5, 7.6, 6.3, 4.4, 5.9];

    it('and forgives it if only the garbage collection has moved', () => {
      innerLinks.forEach((changes, i) => {
        const {forgiven, change, over, shifts} = look(changes);
        expect([forgiven, Math.round(change * 1000), over]).to.deep.equal([true, [-66, -71][i], [1, 0][i]]);
        expect(shifts.map(shift => Math.round(shift * 1000))).to.deep.equal(changes.map(shift => Math.round(shift * 10)));
      });
    });

    it('but not if it loses with all of them', () => {
      ['load+10', 'cpu'].forEach(step => {
        const {forgiven, over} = look(formulas, step);
        expect([forgiven, over]).to.deep.equal([false, 13]);
      });
    });

    it('and forgives two bad moments when the mean is under the limit', () => {
      const {forgiven, change, over} = look([6, 5, ...Array(11).fill(0)]);
      expect([forgiven, change < 0.01, over]).to.deep.equal([true, true, 2]);
    });

    it('but not if the mean is over the limit because of some of them', () => {
      // a collection more that is in the time of 6 of the 13
      const {forgiven, over} = look([...Array(6).fill(5), ...Array(7).fill(0)]);
      expect([forgiven, over]).to.deep.equal([false, 6]);
    });
  });

  describe('ends the second time early', () => {
    // [change of each pair] of a step, with numbers that do not change from run to run
    let seed = 7;
    const random = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
    const isLoss = (changes, rule) => {
      const only = change => ({load: [0], cpu: [1000 * (1 + change)], run: laps(100)});
      const rows = compare({links: changes.map(change => ({base: only(0), head: only(change)}))}, rule);
      return rows.find(({step}) => step === 'cpu').slower;
    };
    // what is measured: the pairs until no loss is possible
    const until = (changes, rule) => {
      const end = changes.findIndex((_, k) => cannotLose(changes.slice(0, k + 1), changes.length, rule));
      return end < 0 ? changes : changes.slice(0, end + 1);
    };

    it('only when all the pairs would give the same answer', () => {
      const seen = {loss: 0, none: 0, early: 0};
      Object.values(RULES).forEach(([, rule]) =>
        [rule.pairs, rule.ofSize].forEach(rounds => {
          for (let i = 0; i < 500; i++) {
            // from a clear win to a clear loss, and the most near the limit
            const middle = rule.limit * (random() * 4 - 1);
            const changes = Array.from({length: rounds}, () => middle + (random() - 0.5) * rule.limit * 6);
            const some = until(changes, rule);
            const loses = isLoss(changes, rule);
            expect(isLoss(some, rule)).to.equal(loses);
            if (loses) expect(some.length).to.equal(rounds);
            seen[loses ? 'loss' : 'none']++;
            if (some.length < rounds) seen.early++;
          }
        })
      );
      expect(Math.min(...Object.values(seen))).to.be.above(200);
    });

    it('and not before', () => {
      const [, rule] = RULES.release;
      // 30 of 40 have to lose, so 10 wins are not enough
      expect(cannotLose(Array(10).fill(-0.05), 40, rule)).to.equal(false);
      expect(cannotLose(Array(11).fill(-0.05), 40, rule)).to.equal(true);
      // behind in all of them, but inside the limit of 1%
      expect(cannotLose(Array(20).fill(0.009), 40, rule)).to.equal(false);
      expect(cannotLose(Array(21).fill(0.009), 40, rule)).to.equal(true);
      expect(cannotLose(Array(40).fill(0.011), 40, rule)).to.equal(false);
    });
  });

  it('finds a smaller loss before a release', () => {
    expect(slower(pairs([2, 2, 2, 2, 2, 2, 2, 2]), RULES.release)).to.have.length(1);
  });

  it('leaves in the list what cannot be compared with a base that loses the page breaks, and nothing more', () => {
    const slow = {...run(100, 40), save: laps(200, 40), read: laps(200, 40)};
    const pair = Array.from({length: 10}, () => ({base: run(100, 40), head: slow}));
    const rows = compare({pageBreaks: pair, links: pair}, RULES.release[0], isComparable);
    const failed = name => rows.filter(row => row.name === name && row.slower).map(({step}) => step);
    expect(failed('pageBreaks')).to.deep.equal(['read warm']);
    expect(failed('links')).to.include.members(['load+1', 'load+40', 'read warm', 'save warm']);
    const others = rows.filter(row => row.other);
    expect(others.map(({name}) => name)).to.not.include('links');
    expect(others.map(({step}) => step)).to.include.members(['load+1', 'load+40', 'cpu', 'save warm']);
  });

  describe('of a case with files of many sizes', () => {
    // how much slower load+3 was with each of them, for the same change
    const measured = {0.7: -3.6, 0.8: -6.6, 0.9: 0.2, 1: 6.5, 1.1: -3.9, 1.2: 1};
    // [name, step, sizes in the mean] of the losses, with `more` percent in each size
    const find = (more, rounds = 5) => {
      const only = time => ({load: [0], cpu: [1000], run: laps(time)});
      const samples = Object.fromEntries(
        Object.entries(measured).map(([size, change]) => [
          `read@${size}`,
          Array.from({length: rounds}, () => ({base: only(100), head: only(100 + change + more)})),
        ])
      );
      return compare(samples, RULES.release[0]);
    };

    it('takes the mean of all, and shows each one', () => {
      const rows = find(0).filter(({step}) => step === 'load+3');
      expect(rows.map(({name}) => name)).to.have.members([...Object.keys(measured).map(size => `read@${size}`), 'read']);
      const last = rows[rows.length - 1];
      expect([last.sizes, Math.round(last.change * 1000)]).to.deep.equal([6, -11]);
      expect(rows.find(({name}) => name === 'read@1').change).to.be.above(0.06);
      expect(find(0).filter(row => row.slower)).to.deep.equal([]);
    });

    it('has the same limit for the mean, and only for it', () => {
      // 0.9% and 1.1%
      expect(find(1.97).filter(row => row.slower)).to.deep.equal([]);
      const slow = find(2.17).filter(row => row.slower);
      expect(slow.map(({step}) => step)).to.include.members(['load+1', 'load+3', 'run warm']);
      expect([...new Set(slow.map(({name}) => name))]).to.deep.equal(['read']);
    });

    it('needs a loss in the same part of the rounds, that are fewer', () => {
      const rounds = lost => {
        const only = time => ({load: [0], cpu: [1000], run: laps(time)});
        const runs = Array.from({length: 5}, (_, k) => ({base: only(100), head: only(k < lost ? 105 : 99)}));
        return compare({'read@1': runs, 'read@1.1': runs}, RULES.release[0]).filter(row => row.slower).length > 0;
      };
      expect([3, 4, 5].map(rounds)).to.deep.equal([false, true, true]);
    });
  });

  describe('with the 40 laps of a release', () => {
    const find = write => {
      const links = Array.from({length: 8}, () => ({base: run(100, 40), head: {...run(100, 40), write}}));
      return compare({links}, RULES.release[0]).filter(row => row.slower).map(({step}) => step);
    };

    it('finds a step that is slower only after 20 laps', () => {
      expect(find([...laps(90, 20), ...laps(105, 20)])).to.deep.equal(['write warm']);
    });

    it('does not mind slower laps from 6 to 10 that the program won before, but it does if it is behind', () => {
      expect(find([50, ...laps(100, 4), ...laps(108, 5), ...laps(100, 30)])).to.deep.equal([]);
      expect(find([...laps(100, 5), ...laps(125, 5), ...laps(100, 30)])).to.deep.equal(['load+10', 'load+20']);
    });

    it('uses the rule of the few laps for a case that takes long and has only 22', () => {
      const failed = (base, head) => {
        const links = Array.from({length: 10}, () => ({base: {...run(100, 22), write: base}, head: {...run(100, 22), write: head}}));
        return compare({links}, RULES.release[0]).filter(row => row.slower).map(({step}) => step);
      };
      // a slow lap that moves from lap 4 to lap 22
      expect(failed([...laps(100, 3), 150, ...laps(100, 18)], [...laps(100, 21), 150])).to.deep.equal([]);
      expect(failed(laps(100, 22), [...laps(100, 5), ...laps(103, 17)])).to.include('write warm');
    });

    it('finds a program that is behind at any moment, also if it wins later', () => {
      expect(find([100, 100, 150, ...laps(90, 37)])).to.deep.equal(['load+3', 'load+5']);
    });
  });
});
