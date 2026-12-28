/* eslint-disable import/no-dynamic-require,import/newline-after-import,no-console */
// node csv-alone-child.js <lib/exceljs.nodejs>: reads and writes a CSV where fast-csv and Day.js cannot be loaded
const Module = require('module');

const load = Module._load;
Module._load = function(name, ...rest) {
  if (/^(@fast-csv|fast-csv|dayjs)(\/|$)/.test(name)) throw new Error(`${name} is not there`);
  return load.call(this, name, ...rest);
};

const {Readable, PassThrough} = require('stream');
const ExcelJS = require(process.argv[2]);

(async () => {
  const workbook = new ExcelJS.Workbook();
  await workbook.csv.read(Readable.from([Buffer.from('a;"b;"\n1;2024-01-02\n')]), {parserOptions: {delimiter: ';', headers: true}});
  const stream = new PassThrough();
  const pieces = [];
  stream.on('data', piece => pieces.push(piece));
  await workbook.csv.write(stream, {dateFormat: 'D MMM YYYY'});
  const files = Object.keys(require.cache).filter(file => /node_modules[\\/](@fast-csv|fast-csv|dayjs)[\\/]/.test(file));
  console.log(JSON.stringify({text: Buffer.concat(pieces).toString(), files}));
})();
