// The work that is measured, with the API of ExcelJS
const fs = require('fs');
const os = require('os');
const path = require('path');
const {ROWS, headers, isDate, isMoney, asText, asCells, asValues} = require('./data');

const file = path.join(os.tmpdir(), 'oxcel-bench.xlsx');

const generate = async (ExcelJS, rows) => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Data');
  rows.forEach(row => sheet.addRow(row));
  return book.xlsx.writeBuffer();
};

module.exports = {
  // addRow and writeBuffer. The values are ready before
  generate: {prepare: asValues, run: generate},

  // From text to a file as people get it: values, formats, widths, a header and a filter
  export: {
    prepare: asText,
    run: async (ExcelJS, rows) => {
      const book = new ExcelJS.Workbook();
      const sheet = book.addWorksheet('Data', {views: [{state: 'frozen', ySplit: 1}]});
      sheet.columns = headers.map((header, c) => ({header, width: c ? 20 : 40}));
      rows.forEach(texts => {
        const row = sheet.addRow(asCells(texts));
        texts.forEach((_, c) => {
          if (isDate(c)) row.getCell(c + 1).numFmt = 'dd/mm/yyyy';
          else if (isMoney(c)) row.getCell(c + 1).numFmt = '#,##0.00';
        });
      });
      const head = sheet.getRow(1);
      head.font = {bold: true, color: {argb: 'FFFFFFFF'}};
      head.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FF173B32'}};
      sheet.autoFilter = {from: {row: 1, column: 1}, to: {row: rows.length + 1, column: headers.length}};
      return book.xlsx.writeBuffer();
    },
  },

  // load, and a look at each cell
  read: {
    // another process wrote it with ExcelJS, so that its memory does not count here
    before: async ExcelJS => fs.writeFileSync(file, Buffer.from(await generate(ExcelJS, asValues()))),
    prepare: () => fs.readFileSync(file),
    run: async (ExcelJS, bytes) => {
      const book = new ExcelJS.Workbook();
      await book.xlsx.load(bytes);
      let cells = 0;
      book.worksheets[0].eachRow(row =>
        row.eachCell(cell => {
          if (cell.value !== null) cells++;
        })
      );
      if (cells !== ROWS * 20) throw new Error(`${cells} cells`);
      return book;
    },
  },
};
