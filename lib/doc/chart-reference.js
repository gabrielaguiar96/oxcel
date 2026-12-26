// The cells that a chart is about: `A2:A13`, `'My sheet'!B1`, `B:B` or `Table[Column]`.
//
// A sheet is known by its object and not by its name, so a reference follows it to another name, and
// knows when it is gone. The sheet may come after the chart, so nobody looks for it before that is needed.
const colCache = require('../utils/col-cache');
const {LOST, MAX, spliceSpan} = require('../utils/references');

const SHEET = /^(?:'((?:[^']|'')+)'|([^'![\]]+))!/;
const END = '\\$?([A-Z]{1,3})?\\$?([1-9]\\d{0,6})?';
const RANGE = new RegExp(`^${END}(?::${END})?$`, 'i');
const TABLE = /^([^'"!:;,()[\]{}]+)(?:\[((?:[^[\]#']|'.)+)\])?$/;

// These need no quotes in a formula. What looks like a cell does
const PLAIN = /^[A-Za-z_\u00c0-\uffff][\w.\u00c0-\uffff]*$/;
const CELL = /^(?:[A-Z]{1,3}\d+|R\d*(?:C\d*)?|C\d*|TRUE|FALSE)$/i;
const quote = name => (PLAIN.test(name) && !CELL.test(name) ? name : `'${name.replace(/'/g, '\'\'')}'`);

// {top, left, bottom, right}, or undefined if it is no range of a sheet
const parseArea = text => {
  const isRange = text.includes(':');
  const [, left = '', top = '', endLeft = '', endTop = ''] = RANGE.exec(text) || [];
  const [right, bottom] = isRange ? [endLeft, endTop] : [left, top];
  // both ends are a cell, or a column, or a row, and a column alone is a name
  if (!(left || top) || !left !== !right || !top !== !bottom) return undefined;
  if (!(left && top) && !isRange) return undefined;
  if ([left, right].some(letters => letters.length === 3 && letters.toUpperCase() > 'XFD')) return undefined;
  const columns = left ? [left, right].map(letters => colCache.l2n(letters.toUpperCase())) : [1, MAX.column];
  const rows = top ? [+top, +bottom] : [1, MAX.row];
  if (Math.max(...rows) > MAX.row) return undefined;
  return {
    top: Math.min(...rows),
    left: Math.min(...columns),
    bottom: Math.max(...rows),
    right: Math.max(...columns),
  };
};

const textOfArea = ({top, left, bottom, right}, $ = '') => {
  const [first, last] = [left, right].map(column => $ + colCache.n2l(column));
  if (top === 1 && bottom === MAX.row) return `${first}:${last}`;
  if (left === 1 && right === MAX.column) return `${$}${top}:${$}${bottom}`;
  const start = `${first}${$}${top}`;
  return top === bottom && left === right ? start : `${start}:${last}${$}${bottom}`;
};

const sheetsOf = ({worksheets, _worksheets}) => worksheets || _worksheets.filter(Boolean);

class ChartReference {
  // `worksheet` has the chart, or is undefined for a chart in a sheet of its own
  constructor(text, {worksheet, workbook}) {
    this.worksheet = worksheet;
    this.workbook = workbook;
    const formula = text.trim().replace(/^=/, '');
    if (formula === LOST) {
      this.isLost = true;
      return;
    }
    const [start = '', quoted, plain] = SHEET.exec(formula) || [];
    const area = parseArea(formula.slice(start.length));
    if (area) {
      this.area = area;
      this.sheetName = quoted ? quoted.replace(/''/g, '\'') : plain;
      if (!start) {
        this.sheet = worksheet;
        this.isWithoutSheet = !worksheet;
      }
      return;
    }
    const [, table, column] = (!start && TABLE.exec(formula)) || [];
    if (!table) {
      this.isWrong = true;
      return;
    }
    this.table = table;
    this.column = column && column.replace(/'(.)/g, '$1');
  }

  // Finds the sheet. This is done before a sheet gets another name or goes away
  settle() {
    if (this.sheet || !this.sheetName) return;
    const name = this.sheetName.toLowerCase();
    this.sheet = sheetsOf(this.workbook).find(sheet => sheet.name.toLowerCase() === name);
  }

  get isGone() {
    this.settle();
    return !!this.isLost || (!!this.sheet && this.workbook.getWorksheet(this.sheet.id) !== this.sheet);
  }

  // as the user writes it. The cells of the sheet with the chart have no name before them, so the same
  // text in a copy of the sheet is about the copy
  get text() {
    if (this.table) {
      return this.column === undefined ? this.table : `${this.table}[${this.column.replace(/[[\]#']/g, '\'$&')}]`;
    }
    if (this.isGone) return LOST;
    const area = textOfArea(this.area);
    if (this.sheet && this.sheet === this.worksheet) return area;
    return `${quote(this.sheet ? this.sheet.name : this.sheetName)}!${area}`;
  }

  // after rows or columns of its sheet came or went. A change is that of ../utils/splice-references
  splice(change) {
    const {area} = this;
    const [first, last] = change.axis === 'row' ? ['top', 'bottom'] : ['left', 'right'];
    if (!area || area[last] < change.start) return;
    const span = spliceSpan(area[first], area[last], change);
    // what goes to the end of the sheet, as the values of a whole column, still does
    const isToEnd = area[last] === MAX[change.axis];
    if (span) this.area = {...area, [first]: span[0], [last]: isToEnd ? area[last] : span[1]};
    else this.isLost = true;
  }

  get rows() {
    return this.area.bottom - this.area.top + 1;
  }

  get columns() {
    return this.area.right - this.area.left + 1;
  }

  // the same with other cells
  withArea(area) {
    const other = Object.create(ChartReference.prototype);
    return Object.assign(other, this, {area});
  }
}

Object.assign(ChartReference, {LOST, MAX, quote, textOfArea, sheetsOf});

module.exports = ChartReference;
