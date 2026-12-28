/* eslint-disable no-console, import/no-dynamic-require, import/no-unresolved, node/no-missing-require */
// One process of bench/speed.js: node bench/speed-one.js folder program file laps
// A program is a case. The ones of many.js have three: name-write only writes, name-read only reads, and
// name reads and writes it again. A gain in one of them must not hide a loss in another
// Prints the time of each call as JSON, in milliseconds. With 0 laps it only writes the file to read. With
// `breaks` it reads and saves it, and prints how many page breaks are left
// SHIFT is how much garbage it makes before anything else, so that all the collections come at other moments
// With EMPTY_MEMORY it collects all the garbage before each step, outside of its time
const junkSize = (process.env.SHIFT || 0) * 4000;
let junk = 0;
for (let i = 0; i < junkSize; i++) junk += [i, i, i, i].length;
const fs = require('fs');
const path = require('path');

const [folder, program, file, laps] = process.argv.slice(2);
const [name, only] = program.split('-');

// Bun.gc(true) also throws away code that is compiled, and this one does not. Node has gc with --expose-gc
const collect = () => (process.versions.bun ? require('bun:jsc').gcAndSweep() : global.gc());
const times = {};
const measure = async (step, work) => {
  if (process.env.EMPTY_MEMORY) collect();
  const from = process.hrtime.bigint();
  const result = await work();
  (times[step] = times[step] || []).push(Number(process.hrtime.bigint() - from) / 1e6);
  return result;
};

const main = async () => {
  const ExcelJS = await measure('load', () => require(folder));
  const cases = {...require('./cases'), ...require('./unusual')};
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
  if (laps === 'breaks') {
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(fs.readFileSync(file));
    const saved = new ExcelJS.Workbook();
    await saved.xlsx.load(await book.xlsx.writeBuffer());
    console.log(saved.getWorksheet('Data').rowBreaks.length);
    return;
  }
  if (cases[name]) {
    const bytes = fs.readFileSync(file);
    const input = name === 'read' ? bytes : await cases[name].prepare(ExcelJS, bytes);
    for (let i = 0; i < laps; i++) await measure('run', () => cases[name].run(ExcelJS, input));
  } else {
    const bytes = fs.readFileSync(file);
    for (let i = 0; i < laps; i++) {
      if (only === 'write' || name === 'small') await measure('write', () => make().xlsx.writeBuffer());
      if (only === 'write') continue;
      const book = new ExcelJS.Workbook();
      await measure('read', () => book.xlsx.load(bytes));
      if (edits[name]) await measure('edit', () => edits[name].edit(book, book.getWorksheet('Data')));
      if (only !== 'read') await measure('save', () => book.xlsx.writeBuffer());
    }
  }
  const {user, system} = process.cpuUsage();
  times.cpu = [(user + system) / 1000];
  // the engine must not leave the garbage out
  if (junk !== junkSize * 4) throw new Error('no garbage');
  // with another engine the times say nothing. Not before them, because this can load a part of the library
  if (require(path.join(folder, 'lib/engine')).engine.name !== 'rust') throw new Error('no binary for this system');
  console.log(JSON.stringify(times));
};

main().catch(error => {
  console.error(error);
  process.exit(1);
});
