// The same work as cases.js, written the way each of these libraries asks for
const {ROWS, headers, isDate, isMoney, asCells} = require('./data');

const DATE = 'dd/mm/yyyy';
const MONEY = '#,##0.00';
const LAST = 'T';
const formatOf = c => {
  if (isDate(c)) return DATE;
  return isMoney(c) ? MONEY : undefined;
};
const check = cells => {
  if (cells !== ROWS * 20) throw new Error(`${cells} cells`);
};

module.exports = {
  hucre: {
    load: () => import('hucre/xlsx'),
    generate: ({writeXlsx}, rows) => writeXlsx({sheets: [{name: 'Data', rows}]}),
    export: ({writeXlsx}, rows) => {
      const style = {
        font: {bold: true, color: {rgb: 'FFFFFF'}},
        fill: {type: 'pattern', pattern: 'solid', fgColor: {rgb: '173B32'}},
      };
      return writeXlsx({
        sheets: [
          {
            name: 'Data',
            columns: headers.map((_, c) => ({width: c ? 20 : 40, numFmt: formatOf(c)})),
            rows: [headers.map(value => ({value, style})), ...rows.map(asCells)],
            freezePane: {rows: 1},
            autoFilter: {range: `A1:${LAST}${rows.length + 1}`},
          },
        ],
      });
    },
    read: async ({readXlsx}, bytes) => {
      // the other libraries always read the styles
      const book = await readXlsx(bytes, {readStyles: true});
      let cells = 0;
      book.sheets[0].rows.forEach(row =>
        row.forEach(value => {
          if (value !== null) cells++;
        })
      );
      check(cells);
      return book;
    },
  },

  documonster: {
    load: () => import('documonster/excel'),
    generate: ({Workbook, Row}, rows) => {
      const book = Workbook.create();
      const sheet = Workbook.addWorksheet(book, 'Data');
      rows.forEach(row => Row.add(sheet, row));
      return Workbook.toBuffer(book);
    },
    export: ({Workbook, Worksheet, Column, Row, Range}, rows) => {
      const book = Workbook.create();
      const sheet = Workbook.addWorksheet(book, 'Data');
      Column.setDefinitions(sheet, headers.map((header, c) => ({header, width: c ? 20 : 40})));
      rows.forEach(texts => Row.add(sheet, asCells(texts)));
      headers.forEach((_, c) => {
        if (formatOf(c)) Column.setNumFmt(sheet, c + 1, formatOf(c));
      });
      Range.setFont(sheet, `A1:${LAST}1`, {bold: true, color: {argb: 'FFFFFFFF'}});
      Range.setFill(sheet, `A1:${LAST}1`, {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FF173B32'}});
      Worksheet.freeze(sheet, 0, 1);
      Worksheet.setAutoFilter(sheet, `A1:${LAST}${rows.length + 1}`);
      return Workbook.toBuffer(book);
    },
    read: async ({Workbook, Row}, bytes) => {
      const book = await Workbook.read(bytes);
      const sheet = Workbook.getWorksheet(book, 1);
      let cells = 0;
      Row.each(sheet, number =>
        Row.getValues(sheet, number, {base: 0}).forEach(value => {
          if (value !== null && value !== undefined) cells++;
        })
      );
      check(cells);
      return book;
    },
  },
};
