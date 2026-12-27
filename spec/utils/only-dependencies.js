// Runs all of oxcel/zip-cases.js with a copy of the library that has nothing but its `dependencies`:
//   node only-dependencies.js <folder of the copy>
const path = require('path');
const cases = require('../oxcel/zip-cases');

const [folder] = process.argv.slice(2);
const ExcelJS = require(path.join(folder, 'excel.js')); // eslint-disable-line import/no-dynamic-require

(async () => {
  const failed = [];
  for (const name of Object.keys(cases)) {
    // eslint-disable-next-line no-await-in-loop
    await cases[name](ExcelJS).catch(({stack}) => failed.push(`${name}: ${stack}`));
  }
  process.stdout.write(JSON.stringify({count: Object.keys(cases).length, failed}));
})();
