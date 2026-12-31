/* eslint-disable no-console, no-await-in-loop */
// How much of a workbook that nobody uses any more is still there after the quick collections of V8, in MB:
// node --expose-gc spec/utils/young-child.js name-of-bench/many.js
const ExcelJS = require('../../excel');
const many = require('../../bench/many');

const [, , name] = process.argv;
const used = () => process.memoryUsage().heapUsed / 1e6;
const median = list => [...list].sort((a, b) => a - b)[list.length >> 1]; // eslint-disable-line no-bitwise

(async () => {
  const book = new ExcelJS.Workbook();
  many[name](book, book.addWorksheet('Data'));
  const bytes = Buffer.from(await book.xlsx.writeBuffer());
  const read = async () => {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes);
    return workbook;
  };
  for (let i = 0; i < 14; i++) await read();
  const left = [];
  global.gc();
  // The full collection drops names and code that the program had, and the first readings after it make them again
  for (let i = 0; i < 12; i++) {
    const before = used();
    await read();
    await new Promise(resolve => setTimeout(resolve, 5));
    global.gc({type: 'minor'});
    global.gc({type: 'minor'});
    if (i >= 5) left.push(used() - before);
  }
  global.gc();
  const before = used();
  const kept = await read();
  global.gc();
  console.log(JSON.stringify({left: median(left), size: used() - before, sheets: kept.worksheets.length}));
})();
