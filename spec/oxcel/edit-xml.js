// Tools for tests that change the XML of a file by hand.
const JSZip = require('jszip');
const {parts} = require('./oracle');

const ExcelJS = verquire('exceljs');

exports.load = async (buffer, lib = ExcelJS) => {
  const workbook = new lib.Workbook();
  await workbook.xlsx.load(buffer);
  return workbook;
};

// `changes` is {name: text, or a function from the old text to the new one}
exports.patch = async (buffer, changes) => {
  const zip = await JSZip.loadAsync(buffer);
  for (const name of Object.keys(changes)) {
    const change = changes[name];
    const before = typeof change === 'function' ? await zip.file(name).async('string') : '';
    const after = typeof change === 'function' ? change(before) : change;
    if (after === before) throw new Error(`nothing changed in ${name}`);
    zip.file(name, after);
  }
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

exports.SHEET = 'xl/worksheets/sheet1.xml';
exports.BOOK = 'xl/workbook.xml';

// the text of one file of a workbook, or undefined
exports.partOf = async (workbook, name) => {
  const part = (await parts(await workbook.xlsx.writeBuffer()))[name];
  return part && part.toString();
};

// a file with one sheet, 'S', with these rows
exports.fileOf = (rows, edit = () => {}) => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('S');
  worksheet.addRows(rows);
  edit(worksheet, workbook);
  return workbook.xlsx.writeBuffer();
};
