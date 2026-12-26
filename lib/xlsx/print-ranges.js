// The ranges of the names `_xlnm.Print_Area` and `_xlnm.Print_Titles`: `'My sheet'!$A$1:$C$9` in a
// file, `A1:C9` in the models. They can also be whole columns (`A:C`), whole rows (`1:9`) or a cell
const END = '\\$?([A-Z]{1,3})?\\$?([1-9]\\d{0,6})?';
const RANGE = new RegExp(`^${END}(?::${END})?$`, 'i');

const decode = text => {
  const [, left = '', top = '', right = left, bottom = top] = RANGE.exec(text) || [];
  // both ends are a cell, or a column, or a row
  if (!(left || top) || !left !== !right || !top !== !bottom) return undefined;
  const isRange = text.includes(':') || !left || !top;
  return {left: left.toUpperCase(), top, right: right.toUpperCase(), bottom, isRange};
};

const encode = ({left, top, right, bottom, isRange}, $) => {
  const end = (col, row) => (col && $ + col) + (row && $ + row);
  return isRange ? `${end(left, top)}:${end(right, bottom)}` : end(left, top);
};

// The text for a file, or undefined if there is no range in `ranges`, that is what the user gave.
// With a name that means nothing, Excel says that the file is damaged
const toFile = (sheetName, ranges) => {
  const quoted = `'${sheetName.replace(/'/g, '\'\'')}'!`;
  const found = String(ranges)
    .split(/&&|,/)
    .map(text => decode(text.trim()))
    .filter(Boolean);
  return found.length ? found.map(range => quoted + encode(range, '$')).join(',') : undefined;
};

// The range in a text of a file, or undefined if it is something else: an error, a formula or a name
const fromFile = text => {
  const at = text.lastIndexOf('!');
  const sheet = text.slice(0, Math.max(at, 0));
  // the numbers of a formula look like rows
  if (!sheet) return undefined;
  if (sheet.startsWith('\'') ? !sheet.endsWith('\'') : /["'()]/.test(sheet)) return undefined;
  const range = decode(text.slice(at + 1));
  return range && encode(range, '');
};

module.exports = {toFile, fromFile};
