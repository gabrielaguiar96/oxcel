// The work that is measured. All the data is made up here, 20,000 rows of 20 columns.
const fs = require('fs');
const os = require('os');
const path = require('path');

const names = ['Ana Example', 'Bruno Fictício', 'Clinic & Co', 'Débora Test', 'Érico <Sample>'];
const ROWS = 20000;
const isDate = c => c === 1 || c === 2;
const isMoney = c => c >= 4 && c <= 7;
const day = i => new Date(Date.UTC(2025, 0, 1 + (i % 700))).toISOString().slice(0, 10);

// as a database or an API gives it: all is text
const asText = () =>
  Array.from({length: ROWS}, (_, i) =>
    Array.from({length: 20}, (__, c) => {
      if (isDate(c)) return day(i + c);
      if (isMoney(c)) return `${(i * 7 + c) % 9000}.${10 + (i % 90)}`;
      return c % 2 ? names[(i + c) % 5] : `Text ${c} of row ${i}`;
    })
  );
const toDate = text => new Date(`${text}T00:00:00Z`);
const asValues = () =>
  asText().map(row =>
    row.map((text, c) => {
      if (isDate(c)) return toDate(text);
      return isMoney(c) ? Number(text) : text;
    })
  );

const headers = Array.from({length: 20}, (_, c) => `Column ${c + 1}`);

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
        const row = sheet.addRow(
          texts.map((text, c) => {
            if (isDate(c)) return toDate(text);
            return isMoney(c) ? Number(text) : text;
          })
        );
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
    },
  },
};
