// The cells that one formula fills: those of an array formula, as {=TRANSPOSE(A1:A3)} or FILTER, and of a what-if
// data table. A text there must be in the cell itself (t="str"), as the result of a formula is. With the number of
// a shared string, or with fonts, Excel shows #VALUE! until it calculates the sheet, and in a workbook that it
// calculates only by hand that may be never.
//
// The cells come in the order of the file, so the formula, in the first cell of its range, comes before the others.
const RANGE = /^\$?([A-Z]{1,3})\$?(\d{1,7}):\$?([A-Z]{1,3})\$?(\d{1,7})$/;
const COLUMNS = 16384;

const columnOf = letters => {
  let n = 0;
  for (let i = 0; i < letters.length; i++) n = (n * 26) + (letters.charCodeAt(i) - 64);
  return n;
};

class FilledCells {
  constructor() {
    // of each column, the last row that is in the range of a formula
    this.until = new Uint32Array(32);
    // of all of them
    this.last = 0;
  }

  // `address` is the cell with the formula. If the range does not start there, Excel does not take it
  add(ref, address) {
    const [, left, top, right, bottom] = RANGE.exec(ref) || [];
    if (!left || left + top !== address) return;
    const first = columnOf(left);
    const end = columnOf(right);
    const row = +bottom;
    if (end > COLUMNS || first > end) return;
    if (end >= this.until.length) {
      const more = new Uint32Array(Math.min(end * 2, COLUMNS) + 1);
      more.set(this.until);
      this.until = more;
    }
    for (let col = first; col <= end; col++) if (this.until[col] < row) this.until[col] = row;
    if (this.last < row) this.last = row;
  }

  has(row, col) {
    return row <= this.last && this.until[col] >= row;
  }

  // `options` of a sheet that is written get the range of this formula
  static note({ref, address}, options) {
    if (typeof ref !== 'string' || !ref.includes(':')) return;
    if (!options.filled) options.filled = new FilledCells();
    options.filled.add(ref, address);
  }
}

module.exports = FilledCells;
