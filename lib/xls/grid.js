// The places of the columns and rows of an .xls
/* eslint-disable no-bitwise */
const EMU_PER_PIXEL = 9525;
const EMU_PER_TWIP = 635;
const EDIT_AS = ['twoCell', 'absolute', 'oneCell', 'absolute'];

const clamp = (value, max) => Math.min(Math.max(value, 0), max);

const COLS = 256;
const ROWS = 65536;

// The pixels of a column for so many characters. Excel takes a number that 8 divides
const usualWidth = characters => Math.ceil(((characters * 7) + 5) / 8) * 8;

// from the start of the sheet to each column or row
const sums = sizes => {
  const starts = new Float64Array(sizes.length);
  for (let i = 1; i < sizes.length; i++) starts[i] = starts[i - 1] + sizes[i - 1];
  return starts;
};

// The columns and rows in EMU. The place of a shape is in parts of them
class Grid {
  // `cols` do not overlap, and start with 1
  constructor({meta, cells, rows}, cols) {
    const {defaultWidth, standardWidth, defaultHeight} = meta;
    const [width] = standardWidth || [];
    const [characters = 8] = defaultWidth || [];
    const usual = width ? (width / 256) * 7 : usualWidth(characters);
    this.widths = new Float64Array(COLS).fill(Math.round(usual) * EMU_PER_PIXEL);
    cols.forEach(col => {
      this.widths.fill(col.hidden ? 0 : Math.round(col.width * 7) * EMU_PER_PIXEL, col.min - 1, col.max);
    });
    this.heights = new Float64Array(ROWS).fill(((defaultHeight && defaultHeight[1]) || 255) * EMU_PER_TWIP);
    for (let i = 0; i < rows.length; i += 4) {
      const [at, height, flags] = rows.subarray(i, i + 3);
      if (flags & 32) this.heights[cells.rows[at] - 1] = 0;
      else if (height) this.heights[cells.rows[at] - 1] = height * EMU_PER_TWIP;
    }
    this.left = sums(this.widths);
    this.top = sums(this.heights);
  }

  // a corner of a shape
  place(col, colPart, row, rowPart) {
    const nativeCol = clamp(col, COLS - 1);
    return {
      nativeCol,
      nativeColOff: Math.round((this.widths[nativeCol] * clamp(colPart, 1024)) / 1024),
      nativeRow: row,
      nativeRowOff: Math.round((this.heights[row] * clamp(rowPart, 256)) / 256),
    };
  }

  rangeOf([flags, left, leftPart, top, topPart, right, rightPart, bottom, bottomPart]) {
    return {
      tl: this.place(left, leftPart, top, topPart),
      br: this.place(right, rightPart, bottom, bottomPart),
      editAs: EDIT_AS[flags & 3],
    };
  }

  // the cells of a box in EMU
  rangeIn({x, y, cx, cy}) {
    const find = (starts, place) => {
      let [from, to] = [0, starts.length - 1];
      while (from < to) {
        const middle = (from + to + 1) >> 1;
        if (starts[middle] <= place) from = middle;
        else to = middle - 1;
      }
      return from;
    };
    const corner = (left, top) => {
      const [nativeCol, nativeRow] = [find(this.left, left), find(this.top, top)];
      return {
        nativeCol,
        nativeColOff: Math.round(Math.max(Math.min(left - this.left[nativeCol], this.widths[nativeCol]), 0)),
        nativeRow,
        nativeRowOff: Math.round(Math.max(Math.min(top - this.top[nativeRow], this.heights[nativeRow]), 0)),
      };
    };
    return {tl: corner(x, y), br: corner(x + cx, y + cy), editAs: 'twoCell'};
  }

  // in EMU
  boxOf({tl, br}) {
    const x = place => this.left[place.nativeCol] + place.nativeColOff;
    const y = place => this.top[place.nativeRow] + place.nativeRowOff;
    return {x: x(tl), y: y(tl), cx: Math.max(x(br) - x(tl), 0), cy: Math.max(y(br) - y(tl), 0)};
  }

  // in pixels
  sizeOf(range) {
    const {cx, cy} = this.boxOf(range);
    return {width: Math.round(cx / EMU_PER_PIXEL), height: Math.round(cy / EMU_PER_PIXEL)};
  }
}

module.exports = {Grid, clamp, usualWidth};
