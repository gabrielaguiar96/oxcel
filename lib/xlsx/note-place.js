const {SheetSizes, EMU_PER_PIXEL} = require('../utils/sheet-sizes');

// Where the box of a note is, when the user says how big it is.

// the size of the box that ExcelJS writes
const DEFAULT = {width: 124, height: 82};

// from the start of the first cell
const START = {left: 6, top: 14};

const MAX = 1e5;

// [cell where it starts, pixels in it, cell where it ends, pixels in it]
const place = (axis, index, offset, pixels) => {
  const size = pixels * EMU_PER_PIXEL;
  const end = axis.startOf(axis.count);
  // the box of a note in the last cells goes back, for there is nothing after them
  const from = Math.max(0, Math.min(axis.startOf(index) + (offset * EMU_PER_PIXEL), end - size));
  return [axis.at(from), axis.at(from + size)].map(at => [at.index, Math.floor(at.offset / EMU_PER_PIXEL)]);
};

const isSize = ({width, height}) => [width, height].every(n => typeof n === 'number' && n > 0 && n <= MAX);

// Gives a comment that has a size its `rect`: the numbers of x:Anchor. `refAddress` is its cell
const setPlace = (comment, sizes = new SheetSizes()) => {
  const {size} = comment.note || {};
  if (!size) return;
  const {width, height} = Object.assign({}, DEFAULT, size);
  if (!isSize({width, height})) {
    throw new Error(`The width and the height of the note of ${comment.ref} must be numbers of pixels above 0`);
  }
  const {col, row} = comment.refAddress;
  const [left, right] = place(sizes.columns, col, START.left, width);
  const [top, bottom] = place(sizes.rows, Math.max(row - 2, 0), START.top, height);
  comment.rect = [...left, ...top, ...right, ...bottom];
  comment.size = {width, height};
};

module.exports = Object.assign(setPlace, {isSize});
