// What the xlsx code and the engines share.
//
// An engine is {name, read(bytes, limits), write(parts, level), piece(part, packing, isLast)}.
// All give promises. `piece` makes a part of a file in a zip: {data, crc, size}.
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

  // The engine cannot read or write this. The original ExcelJS code may.
  Refusal: class Refusal extends Error {},
};
