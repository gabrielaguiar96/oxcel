const {slowSteps} = require('../../bench/speed');

// one process: 3 calls that take this time each
const run = time => ({load: [90], write: [time, time, time], read: [50, 50, 50], save: [20, 20, 20], cpu: [900]});
const pairs = list => ({links: list.map(([base, head]) => ({base: run(base), head: run(head)}))});

describe('The speed check of a pull request', () => {
  it('finds the step that is slower, and only that one', () => {
    const [slow, ...others] = slowSteps(pairs([[100, 130], [101, 128], [99, 131]]));
    expect([slow.name, slow.step, Math.round(slow.slower * 10)]).to.deep.equal(['links', 'write', 3]);
    expect(others).to.deep.equal([]);
  });

  it('does not mind a machine that gets slower for both, or one bad moment', () => {
    expect(slowSteps(pairs([[100, 101], [200, 199], [150, 151]]))).to.deep.equal([]);
    expect(slowSteps(pairs([[100, 101], [100, 400], [100, 99]]))).to.deep.equal([]);
  });

  it('does not mind a faster one', () => {
    expect(slowSteps(pairs([[100, 50], [100, 51], [100, 49]]))).to.deep.equal([]);
  });
});
