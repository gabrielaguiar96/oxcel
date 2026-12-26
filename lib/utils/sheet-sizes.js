'use strict';

const lazy = require('./lazy')({
  Axis: () => require('./axis'),
});

// How big the columns and the rows of a sheet are, in EMU, the unit of drawings. This is what Excel
// shows at 100% with its default font. Nothing here makes a row or a column.

const EMU_PER_PIXEL = 9525;
// A size in the file is a number of EMU, and in the model one of pixels. n / 9525 * 9525 is at times a bit
// less than n
const toEmu = pixels => Math.floor((pixels * EMU_PER_PIXEL) + 1e-6);
const COLUMN = 64 * EMU_PER_PIXEL;
const ROW = 20 * EMU_PER_PIXEL;
const MAX_COLUMNS = 16384;
const MAX_ROWS = 1048576;

// a digit of the default font has 7 pixels
const ofWidth = width => (width > 0 ? Math.trunc((((256 * width) + 18) / 256) * 7) * EMU_PER_PIXEL : 0);
const ofHeight = height => (height > 0 ? Math.round((height * 96) / 72) * EMU_PER_PIXEL : 0);

const propertiesOf = worksheet => (worksheet && worksheet.properties) || {};

const defaultColumn = worksheet => {
  const {defaultColWidth} = propertiesOf(worksheet);
  return defaultColWidth || defaultColWidth === 0 ? ofWidth(defaultColWidth) : COLUMN;
};

const defaultRow = worksheet => {
  const {defaultRowHeight} = propertiesOf(worksheet);
  return defaultRowHeight ? ofHeight(defaultRowHeight) : ROW;
};

const ofColumn = (column, other) => {
  if (!column) return other;
  if (column.hidden) return 0;
  return column.isCustomWidth ? ofWidth(column.width) : other;
};

const ofRow = (row, other) => {
  if (!row) return other;
  if (row.hidden) return 0;
  return row.height ? ofHeight(row.height) : other;
};

// the size of one column or row. The first one is 0
const columnSize = (worksheet, index) =>
  ofColumn(((worksheet && worksheet.columns) || [])[index], defaultColumn(worksheet));

const findRow = (worksheet, index) => {
  if (!worksheet || !(index >= 0)) return undefined;
  return worksheet.findRow ? worksheet.findRow(index + 1) : worksheet.getRow(index + 1);
};

const rowSize = (worksheet, index) => ofRow(findRow(worksheet, index), defaultRow(worksheet));

// The two axes of a sheet, made when they are needed
class SheetSizes {
  // `row` is the one that a streaming writer writes. The worksheet does not have it any more
  constructor(worksheet, row) {
    this.worksheet = worksheet;
    this.row = row;
  }

  get columns() {
    if (!this._columns) {
      const size = defaultColumn(this.worksheet);
      const special = [];
      ((this.worksheet && this.worksheet.columns) || []).forEach((column, index) => {
        const own = ofColumn(column, size);
        if (own !== size && index < MAX_COLUMNS) special.push([index, own]);
      });
      this._columns = new lazy.Axis(size, MAX_COLUMNS, special);
    }
    return this._columns;
  }

  get rows() {
    if (!this._rows) {
      const {worksheet} = this;
      const size = defaultRow(worksheet);
      const special = [];
      const add = (row, index) => {
        const own = ofRow(row, size);
        if (own !== size && index < MAX_ROWS) special.push([index, own]);
      };
      if (this.row) add(this.row, this.row.number - 1);
      const rows = (worksheet && (worksheet._madeRows || worksheet._rows)) || [];
      // a streaming writer does not have the first ones any more
      const first = (worksheet && worksheet._rowZero) || 1;
      rows.forEach((row, index) => row && add(row, index + first - 1));
      // rows of a file that nobody asked for yet
      const source = worksheet && worksheet._lazy;
      if (source) {
        source.attributes.forEach((attributes, k) => {
          const number = source.sheet.rows[k];
          if (!rows[number - 1] && source.index.get(number) === k) add(attributes, number - 1);
        });
        special.sort(([a], [b]) => a - b);
      }
      this._rows = new lazy.Axis(size, MAX_ROWS, special);
    }
    return this._rows;
  }
}

// Only an anchor of two cells can say that a shape stays where it is, or that it changes its size. So
// a picture or a chart with one cell and a size gets the cell where it ends
const placeOf = (range, {columns, rows}) => {
  const {tl, br, ext, editAs} = range;
  if (br || !ext || (editAs !== 'absolute' && editAs !== 'twoCell')) return range;
  const right = columns.at(columns.positionOf(tl.nativeCol, tl.nativeColOff) + toEmu(ext.width));
  const bottom = rows.at(rows.positionOf(tl.nativeRow, tl.nativeRowOff) + toEmu(ext.height));
  return Object.assign({}, range, {
    br: {nativeCol: right.index, nativeColOff: right.offset, nativeRow: bottom.index, nativeRowOff: bottom.offset},
  });
};

module.exports = {SheetSizes, placeOf, columnSize, rowSize, findRow, toEmu, EMU_PER_PIXEL};
