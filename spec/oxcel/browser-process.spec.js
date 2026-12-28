const {spawnSync} = require('child_process');
const path = require('path');

const file = path.join(__dirname, '../../scripts/browser-process.js');

// in a program of its own: it changes the `process` that the bundle gets, and an error comes from outside of any call
const run = (before, code) => {
  const all = `${before}; const process_ = require(${JSON.stringify(file)}); const seen = []; ${code}`;
  const {stdout, stderr, error} = spawnSync(process.execPath, ['-e', all], {encoding: 'utf8', timeout: 20000});
  if (error || stderr) throw error || new Error(stderr);
  return stdout.trim();
};

describe('The process of the files in dist/', () => {
  // [what it has, how it gets there]
  const places = [
    ['setImmediate, as Node', ''],
    [
      'MessageChannel, as a browser',
      `const now = setImmediate; delete global.setImmediate; global.count = 0;
       global.MessageChannel = class {
         constructor() {
           this.port1 = {};
           this.port2 = {postMessage: () => { global.count++; now(() => this.port1.onmessage()); }};
         }
       }`,
    ],
    ['only setTimeout', 'delete global.setImmediate; delete global.MessageChannel'],
  ];

  places.forEach(([name, before]) => {
    it(`nextTick keeps the order and the arguments, and the program can end, with ${name}`, () => {
      const code = `
        process_.nextTick((a, b) => { seen.push(a + b); process_.nextTick(() => seen.push('last')); }, 1, 2);
        process_.nextTick(() => seen.push('second'));
        seen.push('first');
        setTimeout(() => console.log(seen.join()), 200);`;
      expect(run(before, code)).to.equal('first,3,second,last');
    });

    it(`nextTick goes on after an error, with ${name}`, () => {
      const code = `
        process.on('uncaughtException', e => seen.push(e.message));
        process_.nextTick(() => { process_.nextTick(() => seen.push('from inside')); throw new Error('mine'); });
        process_.nextTick(() => seen.push('second'));
        setTimeout(() => console.log(seen.join()), 200);`;
      expect(run(before, code)).to.equal('mine,second,from inside');
    });
  });

  it('does not use setTimeout in a browser', () => {
    const code = `
      global.setTimeout = () => { throw new Error('setTimeout'); };
      process_.nextTick(() => console.log(global.count));`;
    expect(run(places[1][1], code)).to.equal('1');
  });
});
