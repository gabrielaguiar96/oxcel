'use strict';

// The pictures and the charts of a sheet when its rows or columns come or go, and the charts and shapes
// that are kept from a file. As `editAs` says: with 'absolute' they stay where they are, with 'oneCell' (the
// default) they go with the cell that they start in, and with 'twoCell' they get bigger and smaller with
// their cells too.
const {MAX} = require('../utils/references');
const {SheetSizes, EMU_PER_PIXEL} = require('../utils/sheet-sizes');

const FIELDS = {
  row: ['nativeRow', 'nativeRowOff', 'rows', 'height'],
  column: ['nativeCol', 'nativeColOff', 'columns', 'width'],
};

// `change` has only one of `removed` and `inserted`. A corner in a row that goes away is at the start of
// the one that comes there
const moveCorner = (corner, isEnd, {axis, start, removed, inserted}) => {
  const [field, offset] = FIELDS[axis];
  const place = corner[field] + 1;
  if (place < start) return;
  // a picture that ends right above a new row does not touch it
  if (isEnd && inserted && place === start && !corner[offset]) return;
  if (place < start + removed) {
    corner[field] = start - 1;
    corner[offset] = 0;
  } else {
    corner[field] = Math.min(place + inserted - removed, MAX[axis]) - 1;
  }
};

// `shapes` are the places of what is not in the model: {tl, br, editAs}. Call this before the cells move.
// It gives what to do after that
const moveImages = (worksheet, shapes, change) => {
  const {axis, start, removed} = change;
  const [field, offset, name, side] = FIELDS[axis];
  const sizes = () => new SheetSizes(worksheet)[name];
  const at = (own, {[field]: index, [offset]: off}) => own.positionOf(index, off);
  // to a distance from the first row, if it is not there. Rows with one height need no other place
  const put = (own, corner, position) => {
    if (at(own, corner) === position) return;
    const place = own.at(Math.max(position, 0));
    corner[field] = place.index;
    corner[offset] = place.offset;
  };

  const drawn = [...worksheet.getImages(), ...worksheet.getCharts()]
    // the ones in a group are where the group is
    .filter(({isInShape}) => !isInShape)
    .map(({range}) => range);
  // The sizes of the rows take their time, and most changes do not need them
  let before;
  const moves = [];
  drawn.concat(shapes).forEach(range => {
    if (!range || !range.tl) return;
    const {tl, br, ext, editAs} = range;
    const first = tl[field];
    if (editAs !== 'twoCell' && Math.max(first, br ? br[field] : 0) + 1 < start) return;
    // all of it is below the change, and goes with its cells
    const isBelow = editAs !== 'absolute' && first + 1 >= start + removed;
    if (isBelow || (editAs === 'twoCell' && (br || !ext))) {
      moves.push(() => {
        moveCorner(tl, false, change);
        if (br) moveCorner(br, true, change);
      });
      return;
    }
    if (!before) before = sizes();
    const from = at(before, tl);
    if (editAs === 'absolute') {
      const to = br && at(before, br);
      moves.push(after => {
        put(after, tl, from);
        if (br) put(after, br, to);
      });
    } else if (br) {
      const size = at(before, br) - from;
      moves.push(after => {
        moveCorner(tl, false, change);
        br[field] = Math.min(br[field] + tl[field] - first, MAX[axis] - 1);
        put(after, br, at(after, tl) + size);
      });
    } else if (editAs === 'twoCell') {
      // it has a size and no end, and gets the size of its cells
      const size = Math.floor(ext[side] * EMU_PER_PIXEL);
      const {index, offset: off} = before.at(from + size);
      const end = {[field]: index, [offset]: off};
      moves.push(after => {
        moveCorner(tl, false, change);
        moveCorner(end, true, change);
        const now = at(after, end) - at(after, tl);
        if (now !== size) range.ext = {...ext, [side]: now / EMU_PER_PIXEL};
      });
    } else {
      moves.push(() => moveCorner(tl, false, change));
    }
  });
  return () => {
    if (!moves.length) return;
    const after = before && sizes();
    moves.forEach(move => move(after));
  };
};

module.exports = {moveImages};
