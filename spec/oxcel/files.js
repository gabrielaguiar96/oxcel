// Tools for the tests of files that other programs made: they take a file of oxcel and change its XML.
const {Readable} = require('stream');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const SHEET = 'xl/worksheets/sheet1.xml';
const STRINGS = 'xl/sharedStrings.xml';
const STYLES = 'xl/styles.xml';
const BOOK = 'xl/workbook.xml';

const load = async buffer => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  return workbook;
};

// {name: text} of the files in a zip
const texts = async buffer => {
  const zip = await JSZip.loadAsync(buffer);
  const all = {};
  for (const file of Object.values(zip.files)) if (!file.dir) all[file.name] = await file.async('string');
  return all;
};

// `changes` is {name: new text, a function from the old text to the new one, or null to remove it}
const patch = async (buffer, changes) => {
  const zip = await JSZip.loadAsync(buffer);
  for (const [name, change] of Object.entries(changes)) {
    if (change === null) {
      zip.remove(name);
    } else if (typeof change === 'string') {
      zip.file(name, change);
    } else {
      const before = await zip.file(name).async('string');
      const after = change(before);
      if (after === before) throw new Error(`nothing changed in ${name}`);
      zip.file(name, after);
    }
  }
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

// a file with one sheet, 'S'. `edit` gets the sheet and the workbook
const fileOf = (edit = () => {}, options) => {
  const workbook = new ExcelJS.Workbook();
  edit(workbook.addWorksheet('S'), workbook);
  return workbook.xlsx.writeBuffer(options);
};

// a file whose sheet has these rows, as XML
const fileWith = async (rows, changes = {}, edit) =>
  patch(await fileOf(edit || (ws => ws.addRow(['x', 1]))), {
    [SHEET]: xml => xml.replace(/<sheetData>.*<\/sheetData>|<sheetData\/>/, () => `<sheetData>${rows}</sheetData>`),
    ...changes,
  });

// the rows that WorkbookReader gives for each sheet
const stream = async (buffer, options = {}) => {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {styles: 'cache', ...options});
  const sheets = [];
  for await (const sheet of reader) {
    const rows = [];
    for await (const row of sheet) rows.push(row);
    sheets.push(rows);
  }
  return sheets;
};

// a file of WorkbookWriter
const streamOut = async (edit, options = {}) => {
  const chunks = [];
  const {PassThrough} = require('stream');
  const out = new PassThrough();
  out.on('data', chunk => chunks.push(chunk));
  const ended = new Promise(resolve => {
    out.on('end', resolve);
  });
  const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream: out, useStyles: true, useSharedStrings: true, ...options});
  edit(workbook.addWorksheet('S'), workbook);
  await workbook.commit();
  await ended;
  return Buffer.concat(chunks);
};

module.exports = {ExcelJS, SHEET, STRINGS, STYLES, BOOK, load, texts, patch, fileOf, fileWith, stream, streamOut};
