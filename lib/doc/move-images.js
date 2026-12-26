'use strict';

// The pictures and the charts of a sheet when its rows or columns come or go, as `editAs` says: with 'absolute' they
// stay, with 'oneCell' (the default) they go with the cell that they start in, and with 'twoCell' they
// get bigger and smaller with their cells too.
const {MAX} = require('../utils/references');

const FIELDS = {row: ['nativeRow', 'nativeRowOff'], column: ['nativeCol', 'nativeColOff']};

// `change` has only one of `removed` and `inserted`. A corner in a row that goes away is at the start of
// the one that comes there
const moveCorner = (anchor, isEnd, {axis, start, removed, inserted}) => {
  const [field, offset] = FIELDS[axis];
  const place = anchor[field] + 1;
  if (place < start) return;
  // a picture that ends right above a new row does not touch it
  if (isEnd && inserted && place === start && !anchor[offset]) return;
  if (place < start + removed) {
    anchor[field] = start - 1;
    anchor[offset] = 0;
  } else {
    anchor[field] = Math.min(place + inserted - removed, MAX[axis]) - 1;
  }
};

const moveImages = (worksheet, change) => {
  const [field] = FIELDS[change.axis];
  [...worksheet.getImages(), ...worksheet.getCharts()].forEach(({range, isInShape}) => {
    // the ones in a group are where the group is
    if (isInShape || !range || !range.tl || range.editAs === 'absolute') return;
    const {tl, br} = range;
    const before = tl[field];
    moveCorner(tl, false, change);
    if (!br) return;
    if (range.editAs === 'twoCell') moveCorner(br, true, change);
    else br[field] = Math.min(br[field] + tl[field] - before, MAX[change.axis] - 1);
  });
};

module.exports = {moveImages};
