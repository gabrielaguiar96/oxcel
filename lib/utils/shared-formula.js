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

// The formula as it is `down` rows below and `right` columns to the right. With `wrap` it goes on at
// the other side of the sheet, as Excel does for a rule of many cells, and not for a copy
function moveFormula(formula, down, right, wrap = false) {
  // a row or a column, or undefined out of the sheet
  const place = (line, max) => {
    if (wrap) return ((((line - 1) % max) + max) % max) + 1;
    return line < 1 || line > max ? undefined : line;
  };

  // A:B or 1:2. What is none of them stays
  const slideLines = (part, dollar1, line1, dollar2, line2) => {
    const isRows = line1 <= MAX_ROW && line2 <= MAX_ROW;
    const isColumns = [line1, line2].every(line => /^[a-z]/i.test(line) && (line.length < 3 || line.toUpperCase() <= 'XFD'));
    if (!isRows && !isColumns) return part;
    const slide = (dollar, line) => {
      if (isRows) return place(+line + (dollar ? 0 : down), MAX_ROW);
      return place(colCache.l2n(line.toUpperCase()) + (dollar ? 0 : right), MAX_COLUMN);
    };
    const lines = [slide(dollar1, line1), slide(dollar2, line2)];
    if (lines.includes(undefined)) return '#REF!';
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
    // no sheet has this row, so it is a name too
    if (wrap && rowStr > MAX_ROW) {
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
    col = place(col, MAX_COLUMN);
    row = place(row, MAX_ROW);
    // out of the sheet, as when one copies the cell in Excel
    if (col === undefined || row === undefined) return '#REF!';
    return (colDollar || '') + colCache.n2l(col) + (rowDollar || '') + row;
  });
}

function slideFormula(formula, fromCell, toCell) {
  const from = colCache.decode(fromCell);
  const to = colCache.decode(toCell);
  return moveFormula(formula, to.row - from.row, to.col - from.col);
}

module.exports = {
  partRx,
  MAX_ROW,
  MAX_COLUMN,
  moveFormula,
  slideFormula,
};
