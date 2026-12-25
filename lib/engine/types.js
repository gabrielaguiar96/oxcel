// What the xlsx code and the engines share.

// Kinds of cell in the packed columns of a sheet. What `values[i]` means:
module.exports = {
  EMPTY: 0, // nothing: a cell with a style only
  NUMBER: 1, // the number
  SHARED: 2, // index in the shared strings
  BOOLEAN: 3, // 1 or 0
  XML: 4, // writing: index in `sheet.xml`, the text of the whole <c> element
  STRING: 5, // reading: index in `sheet.strings`
  SPECIAL: 6, // reading: index in `sheet.special`, the cell models that need the ExcelJS code

  // The engine cannot read or write this. The original ExcelJS code may.
  Refusal: class Refusal extends Error {},
};
