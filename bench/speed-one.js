/* eslint-disable no-console, import/no-dynamic-require */
// One process of bench/speed.js: node bench/speed-one.js folder case file laps
// Prints the time of each call as JSON, in milliseconds. With 0 laps it only writes the file to read
const fs = require('fs');
const path = require('path');

const [folder, name, file, laps] = process.argv.slice(2);

const times = {};
const measure = async (step, work) => {
  const from = process.hrtime.bigint();
  const result = await work();
  (times[step] = times[step] || []).push(Number(process.hrtime.bigint() - from) / 1e6);
  return result;
};

const main = async () => {
  const ExcelJS = await measure('load', () => require(folder));
  const cases = require('./cases');
  const many = require('./many');
  const edits = require('./edits');
  const make = () => {
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet('Data');
    if (many[name]) many[name](book, sheet);
    else if (edits[name]) edits[name].make(book, sheet);
    else sheet.addRow([1, 'text', new Date(0)]);
    return book;
  };

  if (laps === '0') {
    const {generate} = cases;
    const bytes = await (cases[name] ? generate.run(ExcelJS, generate.prepare()) : make().xlsx.writeBuffer());
    fs.writeFileSync(file, Buffer.from(bytes));
    return;
  }
  if (cases[name]) {
    const input = name === 'read' ? fs.readFileSync(file) : cases[name].prepare();
    for (let i = 0; i < laps; i++) await measure('warm', () => cases[name].run(ExcelJS, input));
  } else {
    const bytes = fs.readFileSync(file);
    for (let i = 0; i < laps; i++) {
      if (!edits[name]) await measure('write', () => make().xlsx.writeBuffer());
      const book = new ExcelJS.Workbook();
      await measure('read', () => book.xlsx.load(bytes));
      if (edits[name]) await measure('edit', () => edits[name].edit(book, book.getWorksheet('Data')));
      await measure('save', () => book.xlsx.writeBuffer());
    }
  }
  const {user, system} = process.cpuUsage();
  times.cpu = [(user + system) / 1000];
  // with another engine the times say nothing. Not before them, because this can load a part of the library
  if (require(path.join(folder, 'lib/engine')).engine.name !== 'rust') throw new Error('no binary for this system');
  console.log(JSON.stringify(times));
};

main().catch(error => {
  console.error(error);
  process.exit(1);
});
