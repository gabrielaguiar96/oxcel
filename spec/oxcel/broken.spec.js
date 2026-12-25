// Broken and strange files must give what the original ExcelJS gives, be it a workbook or an
// error, and must never end the process. To try more of them: node scripts/fuzz.js
const fuzz = require('../../scripts/fuzz');

const engines = verquire('engine');

// these found a difference once
const FOUND = [4, 7, 99, 114, 130, 275, 318, 325, 366, 457, 459, 550, 566, 666, 719, 1053, 1221, 1386, 1628, 1637, 10893, 21095, 22556, 50019];

describe('broken files', function() {
  this.timeout(60000);
  const {strict} = engines;
  before(() => {
    engines.strict = false;
  });
  after(() => {
    engines.strict = strict;
  });

  const expectSame = ({same, different}) => {
    different.forEach(({seed, name, expected, actual}) => {
      expect(actual, `seed ${seed} ${name}`).to.equal(expected);
    });
    expect(same).to.be.above(0);
  };

  it('reads 300 files broken at random like the original', async () => {
    expectSame(await fuzz(5000, 300));
  });

  FOUND.forEach(seed => {
    it(`reads the file of seed ${seed} like the original`, async () => {
      expectSame(await fuzz(seed, 1));
    });
  });
});
