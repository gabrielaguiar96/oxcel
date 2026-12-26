// Tools to look inside a file, and to change it as another program would write it.
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

exports.SHEET = 'xl/worksheets/sheet1.xml';
exports.TABLE = 'xl/tables/table1.xml';

exports.load = async (buffer, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer, options);
  return workbook;
};

// `changes`: {name: xml => xml}
exports.patch = async (buffer, changes) => {
  const zip = await JSZip.loadAsync(buffer);
  for (const name of Object.keys(changes)) {
    const file = zip.file(name);
    zip.file(name, changes[name](file ? await file.async('string') : ''));
  }
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

// a workbook, or the content of a file
exports.xmlOf = async (source, name = exports.SHEET) => {
  const buffer = source.xlsx ? await source.xlsx.writeBuffer() : source;
  const file = (await JSZip.loadAsync(buffer)).file(name);
  return file ? file.async('string') : undefined;
};
