// Which warnings may say that a value of a cell, or the name of a sheet, is not what the file has. For
// `warnings: 'cells'` of lib/isolated
const FEATURES = new Set([
  'memory',
  'incomplete',
  'encoding',
  'delimiter',
  'sheetNames',
  'renamedSheets',
  'mergedCells',
  // without them a date is a number
  'styles',
]);

// Many warnings have the feature `parts`, and these are about cells
const known = new WeakSet();

const PARTS = /^xl\/(?:workbook\.xml|_rels\/workbook\.xml\.rels|styles\.xml|sharedStrings\.xml|worksheets\/sheet\d+\.xml)$/;

module.exports = {
  // gives the warning
  mark(warning) {
    known.add(warning);
    return warning;
  },
  hasCells: part => PARTS.test(part),
  isAboutCells: warning => FEATURES.has(warning.feature) || known.has(warning),
};
