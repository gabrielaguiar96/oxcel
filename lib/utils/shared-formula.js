const colCache = require('./col-cache');

const MAX_COLUMN = 16384;
const MAX_ROW = 1048576;

// Texts, names in quotes, names in [], whole columns or rows (A:B, 1:2), and words (with the sign
// that says that it is not a cell). Each character is read once, so a formula made to be slow takes
// no time
const LINE = '(\\$?)([a-z]{1,3}|[1-9]\\d{0,6})';
const WORD = '[\\w$.\\\\?\\u0080-\\uffff]';
const partRx = new RegExp(`"[^"]*"|'[^']*'|\\[[^[\\]]*]|${LINE}:${LINE}(?!${WORD}|[!(])|${WORD}+[!(]?`, 'gi');
const CRrx = /^([$])?([a-z]+)([$])?([1-9][0-9]*)$/i;

function slideFormula(formula, fromCell, toCell) {
  const offset = colCache.decode(fromCell);
  const to = colCache.decode(toCell);
  const right = to.col - offset.col;
  const down = to.row - offset.row;

  // A:B or 1:2. What is none of them stays
  const slideLines = (part, dollar1, line1, dollar2, line2) => {
    const isRows = line1 <= MAX_ROW && line2 <= MAX_ROW;
    const isColumns = [line1, line2].every(line => /^[a-z]/i.test(line) && (line.length < 3 || line.toUpperCase() <= 'XFD'));
    if (!isRows && !isColumns) return part;
    const slide = (dollar, line) => {
      if (isRows) return +line + (dollar ? 0 : down);
      return colCache.l2n(line.toUpperCase()) + (dollar ? 0 : right);
    };
    const lines = [slide(dollar1, line1), slide(dollar2, line2)];
    if (lines.some(line => line < 1 || line > (isRows ? MAX_ROW : MAX_COLUMN))) return '#REF!';
    const [first, last] = isRows ? lines : lines.map(line => colCache.n2l(line));
    return `${dollar1}${first}:${dollar2}${last}`;
  };

  return formula.replace(partRx, (part, dollar1, line1, dollar2, line2) => {
    if (line1) {
      return slideLines(part, dollar1, line1, dollar2, line2);
    }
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
      col += right;
    }
    if (!rowDollar) {
      row += down;
    }
    // out of the sheet, as when one copies the cell in Excel
    if (col < 1 || col > MAX_COLUMN || row < 1 || row > MAX_ROW) return '#REF!';
    return (colDollar || '') + colCache.n2l(col) + (rowDollar || '') + row;
  });
}

module.exports = {
  slideFormula,
};
