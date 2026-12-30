// What the xlsx code and the engines share.
//
// An engine is {name, read(bytes, limits), write(parts, level), piece(part, packing, isLast)}.
// All give promises. `piece` makes a part of a file in a zip: {data, crc, size}.
// `open(isSheet, isStored)` gives a reader for a sheet, or for the shared strings, that is still
// on its way. Its `read(bytes)` takes some compressed bytes, or none if there are no more, and
// gives a promise of a block:
//   used           how many of the bytes are done. The others must come again
//   isEnd          if the file ends here. Until then the caller must go on
//   before         bytes of XML before the first row or string
//   sheet          rows that are complete. It has no `shares`: the text of a shared formula says what
//                  it is, `\0si\0ref\0text`. In the cells that only use it, the last two are empty
//   strings, xml   or strings that are complete, as in `read`
//   after          bytes of XML after the last one, or all that comes after something that the
//                  engine does not know. That is also a row or string of more than 32 MB
// After `stop()` the blocks say only where the file ends.
//
// `shares` of a sheet is {data, names}: what some formulas have in their tags. `data` has four numbers for each of
// them: which formula it is, and then its t, si and ref as places in `names`, from 1 on. 0 is one that is not there.
//
// `attributes` of a sheet is {rows, texts}: the places in `rows` of those that have some, and their texts, that `get(i)`
// gives. To write, `texts` is an array with three for each of these rows: what comes before `spans`, after it, and at
// the end.
//
// Kinds of cell in the packed columns of a sheet, and what `values[i]` means:
module.exports = {
  EMPTY: 0, // nothing: a cell with a style only
  NUMBER: 1, // the number
  SHARED: 2, // index in the shared strings
  BOOLEAN: 3, // 1 or 0
  XML: 4, // index in `xml`: the text of the whole <c> element, from or for CellXform
  RESULT: 5, // index in `strings`: text of <v> in a cell with t="str". Without
             // FORMULA only when writing
  STRING: 6, // only when reading. Index in `strings`: text of <is><t>
  ERROR: 7, // only when reading. Index in `strings`
  FORMULA: 16, // flag: the cell has the next formula of `formulas`. The rest is the result

  // Small sheets that are written share the arrays of one `block`, and `place` says which part is theirs: its first
  // row, how many, its first cell, how many. This gives a sheet with arrays of its own
  ownColumns: sheet => {
    const {block, place, ...others} = sheet;
    if (!block) return sheet;
    const [row, rows, cell, cells] = place;
    return {
      ...others,
      rows: block.rows.subarray(row, row + rows),
      ends: block.ends.subarray(row, row + rows),
      spans: block.spans.subarray(row * 2, (row + rows) * 2),
      cols: block.cols.subarray(cell, cell + cells),
      types: block.types.subarray(cell, cell + cells),
      values: block.values.subarray(cell, cell + cells),
      styles: block.styles.subarray(cell, cell + cells),
    };
  },

  // The engine cannot read or write this. The original ExcelJS code may.
  Refusal: class Refusal extends Error {},
};
