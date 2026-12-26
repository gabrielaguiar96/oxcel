// The values that a chart keeps of its cells, for programs that show the chart and do not look at the
// cells. They are taken row by row, so the streaming writer can do the same with rows that it does not keep.
const Enums = require('../../doc/enums');
const lazy = require('../../utils/lazy')({
  utils: () => require('../../utils/utils'),
});

const {ValueType} = Enums;

// what a date without a format has in the file
const DATE_FORMAT = 'm/d/yyyy';
const MAX_ROW = 1048576;
const MAX_COLUMN = 16384;

const wordsOf = value => {
  if (value && Array.isArray(value.richText)) return value.richText.map(({text}) => text).join('');
  return value === undefined || value === null ? '' : String(value);
};

const isDate = value => Object.prototype.toString.call(value) === '[object Date]';

// A number, a text, a date or {error}. Undefined if the cell is empty, and null for a formula without a result
const valueOf = cell => {
  switch (cell.type) {
    case ValueType.Null:
    case ValueType.Merge:
      return undefined;
    case ValueType.Formula: {
      const {result} = cell;
      if (result === undefined || result === null) return null;
      return result.richText ? wordsOf(result) : result;
    }
    case ValueType.RichText:
    case ValueType.Hyperlink:
      return wordsOf(cell.text);
    default:
      return cell.value;
  }
};

class CellValues {
  // `area` is {top, left, bottom, right}
  constructor(area, {date1904, withHidden}) {
    this.area = area;
    this.date1904 = date1904;
    this.withHidden = withHidden;
    // the values in their order, row by row, with undefined for an empty cell
    this.values = [];
    // with the empty ones at the end, that are not in the list
    this.count = 0;
    this.next = area.top;
    this.formatCode = undefined;
    this.isDates = false;
    // false if a value is not known
    this.isWhole = true;
  }

  isHiddenColumn(columns, number) {
    const column = columns && columns[number - 1];
    return !this.withHidden && !!column && !!column.hidden;
  }

  // The rows come in their order. `row` is undefined if there is none
  add(row, number, columns) {
    const {area, values} = this;
    if (number < area.top || number > area.bottom) return;
    if (row && row.hidden && !this.withHidden) {
      this.next = number + 1;
      return;
    }
    this._skipTo(number, columns);
    for (let column = area.left; column <= area.right; column++) {
      if (this.isHiddenColumn(columns, column)) continue;
      const cell = row && row.findCell(column);
      values.push(cell ? this._take(cell) : undefined);
    }
    this.next = number + 1;
  }

  // the rows that are not there are empty
  _skipTo(number, columns) {
    if (this.next >= number) return;
    const width = this._widthOf(columns);
    this.values.length += (number - this.next) * width;
    this.next = number;
  }

  _widthOf(columns) {
    const {left, right} = this.area;
    let width = 0;
    for (let column = left; column <= right; column++) if (!this.isHiddenColumn(columns, column)) width++;
    return width;
  }

  // `last` is the last row with something in it: whole columns have no more values than that, and a whole
  // row has none after its last cell
  finish(last, columns) {
    const {top, left, bottom, right} = this.area;
    const end = bottom === MAX_ROW ? Math.max(last, top) : bottom;
    const empty = Math.max(0, end + 1 - this.next) * this._widthOf(columns);
    this.count = this.values.length + empty;
    if (top === bottom && right === MAX_COLUMN && left !== right) {
      let count = this.values.length;
      while (count > 1 && this.values[count - 1] === undefined) count--;
      this.count = count;
    }
    return this;
  }

  _take(cell) {
    const value = valueOf(cell);
    if (value === null) {
      this.isWhole = false;
      return undefined;
    }
    if (value === undefined) return undefined;
    const isTime = isDate(value);
    if (isTime ? Number.isNaN(value.getTime()) : typeof value === 'number' && !Number.isFinite(value)) {
      return {error: '#NUM!'};
    }
    if (isTime) this.isDates = true;
    if (this.formatCode === undefined && (isTime || typeof value === 'number')) {
      const {numFmt} = cell;
      this.formatCode = (numFmt && numFmt.formatCode) || numFmt || (isTime ? DATE_FORMAT : 'General');
    }
    return value;
  }

  get isText() {
    return this.values.some(value => typeof value === 'string');
  }

  // callback(value, place) for those that are not empty. A date is a number, as in the cell, or with
  // `asText` a text that people can read: Excel would write it with the format of the cell
  each(callback, asText) {
    this.values.forEach((value, place) => {
      if (value === undefined) return;
      if (!isDate(value)) callback(value, place);
      else if (asText) callback(value.toISOString().replace(/T00:00.*|:\d\d\.\d+Z$/, '').replace('T', ' '), place);
      else callback(lazy.utils.dateToExcel(value, this.date1904, this.formatCode), place);
    });
  }
}

// All of an area of a worksheet. No cell is made
const readCells = (worksheet, area, options) => {
  const found = new CellValues(area, options);
  const last = Math.min(area.bottom, worksheet.rowCount);
  const {columns} = worksheet;
  for (let number = area.top; number <= last; number++) found.add(worksheet.findRow(number), number, columns);
  return found.finish(last, columns);
};

module.exports = {CellValues, readCells, DATE_FORMAT};
