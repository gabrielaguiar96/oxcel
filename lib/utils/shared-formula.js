const colCache = require('./col-cache');

// Texts, names in quotes, names in [], and words (with the sign that says that it is not a cell).
// Each character is read once, so a formula made to be slow takes no time
const partRx = /"[^"]*"|'[^']*'|\[[^[\]]*]|[\w$.\\?\u0080-\uffff]{2,}[!(]?/g;
const CRrx = /^([$])?([a-z]+)([$])?([1-9][0-9]*)$/i;

function slideFormula(formula, fromCell, toCell) {
  const offset = colCache.decode(fromCell);
  const to = colCache.decode(toCell);
  return formula.replace(partRx, part => {
    const match = CRrx.exec(part);
    if (!match) {
      return part;
    }
    const colDollar = match[1];
    const colStr = match[2].toUpperCase();
    const rowDollar = match[3];
    const rowStr = match[4];
    if (colStr.length > 3 || (colStr.length === 3 && colStr > 'XFD')) {
      // > XFD is the highest col number in excel 2007 and beyond, so this is a named range
      return part;
    }
    let col = colCache.l2n(colStr);
    let row = parseInt(rowStr, 10);
    if (!colDollar) {
      col += to.col - offset.col;
    }
    if (!rowDollar) {
      row += to.row - offset.row;
    }
    // out of the sheet, as when one copies the cell in Excel
    if (col < 1 || col > 16384 || row < 1 || row > 1048576) return '#REF!';
    return (colDollar || '') + colCache.n2l(col) + (rowDollar || '') + row;
  });
}

module.exports = {
  slideFormula,
};
