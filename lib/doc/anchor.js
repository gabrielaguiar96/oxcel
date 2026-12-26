'use strict';

const colCache = require('../utils/col-cache');
const {columnSize, rowSize, findRow} = require('../utils/sheet-sizes');

// a cell and how far a point is in it, as one number. The end of a cell is not in it
const join = (index, offset, size) => index + (size > 0 ? Math.min(size - 1, offset) / size : 0);

class Anchor {
  constructor(worksheet, address, offset = 0) {
    this.worksheet = worksheet;

    if (!address) {
      this.nativeCol = 0;
      this.nativeColOff = 0;
      this.nativeRow = 0;
      this.nativeRowOff = 0;
    } else if (typeof address === 'string') {
      const decoded = colCache.decodeAddress(address);
      this.nativeCol = decoded.col + offset;
      this.nativeColOff = 0;
      this.nativeRow = decoded.row + offset;
      this.nativeRowOff = 0;
    } else if (address.nativeCol !== undefined) {
      this.nativeCol = address.nativeCol || 0;
      this.nativeColOff = address.nativeColOff || 0;
      this.nativeRow = address.nativeRow || 0;
      this.nativeRowOff = address.nativeRowOff || 0;
    } else if (address.col !== undefined) {
      this.col = address.col + offset;
      this.row = address.row + offset;
    } else {
      this.nativeCol = 0;
      this.nativeColOff = 0;
      this.nativeRow = 0;
      this.nativeRowOff = 0;
    }
  }

  static asInstance(model) {
    return model instanceof Anchor || model == null ? model : new Anchor(model);
  }

  get col() {
    return join(this.nativeCol, this.nativeColOff, columnSize(this.worksheet, this.nativeCol));
  }

  set col(v) {
    this.nativeCol = Math.floor(v);
    this.nativeColOff = Math.floor((v - this.nativeCol) * columnSize(this.worksheet, this.nativeCol));
  }

  get row() {
    return join(this.nativeRow, this.nativeRowOff, rowSize(this.worksheet, this.nativeRow));
  }

  set row(v) {
    this.nativeRow = Math.floor(v);
    this.nativeRowOff = Math.floor((v - this.nativeRow) * rowSize(this.worksheet, this.nativeRow));
  }

  // The next two are not in the unit of the offsets. They are here for those who use them
  get colWidth() {
    const {columns} = this.worksheet || {};
    const column = columns && columns[this.nativeCol];
    return column && column.isCustomWidth ? Math.floor(column.width * 10000) : 640000;
  }

  get rowHeight() {
    const row = findRow(this.worksheet, this.nativeRow);
    return row && row.height ? Math.floor(row.height * 10000) : 180000;
  }

  get model() {
    return {
      nativeCol: this.nativeCol,
      nativeColOff: this.nativeColOff,
      nativeRow: this.nativeRow,
      nativeRowOff: this.nativeRowOff,
    };
  }

  set model(value) {
    this.nativeCol = value.nativeCol;
    this.nativeColOff = value.nativeColOff;
    this.nativeRow = value.nativeRow;
    this.nativeRowOff = value.nativeRowOff;
  }
}

module.exports = Anchor;
