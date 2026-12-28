// What a person sees in a file of the bench, read with ExcelJS
const ExcelJS = require('exceljs');

const argb = color => color && (color.argb || '').slice(-6);

module.exports = async bytes => {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(bytes);
  const [sheet] = book.worksheets;
  const cell = (row, column) => sheet.getRow(row).getCell(column);
  return {
    rows: sheet.rowCount,
    columns: sheet.columnCount,
    values: [1, 2, 3, 20000].map(row => sheet.getRow(row).values.slice(1)),
    date: cell(5, 2).numFmt,
    money: cell(5, 5).numFmt,
    head: [cell(1, 1).font && !!cell(1, 1).font.bold, cell(1, 1).fill && argb(cell(1, 1).fill.fgColor)],
    widths: [1, 2, 20].map(column => Math.round(sheet.getColumn(column).width || 0)),
    frozen: (((sheet.views || [])[0] || {}).ySplit || 0),
    filter: sheet.autoFilter,
  };
};
