/* eslint-disable node/no-unsupported-features/es-builtins */
// Do all the libraries do the same work? Reads their files with ExcelJS: node bench/check.js
const assert = require('assert');
const ExcelJS = require('exceljs');
const cases = require('./cases');
const others = require('./others');
const look = require('./look');

const works = {
  oxcel: async () => [require('..'), name => cases[name].run],
  ...Object.fromEntries(Object.entries(others).map(([lib, work]) => [lib, async () => [await work.load(), name => work[name]]])),
};

(async () => {
  for (const name of ['generate', 'export']) {
    const input = cases[name].prepare();
    const expected = await look(await cases[name].run(ExcelJS, input));
    for (const [lib, load] of Object.entries(works)) {
      const [library, work] = await load();
      const actual = await look(Buffer.from(await work(name)(library, input)));
      // each library has its own default format for a date without one
      if (name === 'generate') {
        assert(/y/.test(actual.date), actual.date);
        actual.date = expected.date;
      }
      assert.deepStrictEqual(actual, expected, `${lib} ${name}`);
      console.log('same', name, lib);
    }
  }
  await cases.read.before(ExcelJS);
  const bytes = cases.read.prepare();
  const first = cases.read;
  const book = await first.run(ExcelJS, bytes);
  const [, date, , , money] = book.worksheets[0].getRow(5).values.slice(1);
  const hucre = await others.hucre.read(await others.hucre.load(), bytes);
  const documonster = await others.documonster.load();
  const read = await others.documonster.read(documonster, bytes);
  const sheet = documonster.Workbook.getWorksheet(read, 1);
  [hucre.sheets[0].rows[4], documonster.Row.getValues(sheet, 5, {base: 0})].forEach(row => {
    assert.deepStrictEqual([new Date(row[1]).getTime(), row[4]], [date.getTime(), money]);
    assert(row[1] instanceof Date);
  });
  console.log('same read');
})().catch(error => {
  console.error(error);
  process.exit(1);
});
