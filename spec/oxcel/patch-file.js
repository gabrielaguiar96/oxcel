// Tools of the tests that change the XML of a file by hand.
const {PassThrough} = require('stream');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

exports.load = async (buffer, options) => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer, options);
  return wb;
};

// `changes`: {name: text => text, or a new content, or null to remove it}
exports.patchFile = async (buffer, changes) => {
  const zip = await JSZip.loadAsync(buffer);
  for (const [name, change] of Object.entries(changes)) {
    if (change === null) zip.remove(name);
    else zip.file(name, typeof change === 'function' ? change(await zip.file(name).async('string')) : change);
  }
  return zip.generateAsync({type: 'nodebuffer'});
};

// what the streaming writer writes, after `fill` made its sheets
exports.streamed = async (fill, options) => {
  const chunks = [];
  const stream = new PassThrough();
  stream.on('data', chunk => chunks.push(chunk));
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useStyles: true, ...options});
  await fill(wb);
  await wb.commit();
  return Buffer.concat(chunks);
};
