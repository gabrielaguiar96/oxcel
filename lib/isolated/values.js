// The values of cells for an import: a number, a text, true or false, a date, an error or nothing

const textOf = value => (value && value.richText ? value.richText.map(({text}) => text).join('') : value);

// Not by its `formula`: a data table has none, and neither has a cell whose shared formula is lost
const isFormula = value =>
  !(value instanceof Date) && [value.error, value.richText, value.hyperlink, value.text].every(part => part === undefined);

// null for a hole too, so that every column has something
const toPlain = value => {
  if (value === undefined || value === null) return null;
  if (typeof value !== 'object' || value instanceof Date) return value;
  if (isFormula(value)) return toPlain(value.result);
  // not a text: '#N/A' could be one that somebody wrote
  if (value.error !== undefined) return {error: value.error};
  if (value.richText) return textOf(value);
  return toPlain(textOf(value.text));
};

// 1 for a formula whose result is not in the file: the program that wrote it did not calculate
const countFormulas = value => (value && isFormula(value) && (value.result === undefined || value.result === null) ? 1 : 0);

// about how many bytes a value needs, without its place in the row
const sizeOf = value => {
  if (typeof value === 'string') return value.length;
  if (typeof value !== 'object' || value === null || value instanceof Date) return 8;
  let size = 8;
  Object.keys(value).forEach(key => {
    size += key.length + sizeOf(value[key]);
  });
  return size;
};

// The values of a row, where the cells of a merged area that are not its first one are holes
const withoutRepeats = row => {
  const {values} = row;
  let count = 0;
  values.forEach((value, col) => {
    // a cell that is only a value is in no merged area
    const slot = row._slots[col - 1];
    if (slot && slot.isMerged && slot.master !== slot) delete values[col];
    else count = col + 1;
  });
  values.length = count;
  return values;
};

module.exports = {toPlain, countFormulas, sizeOf, withoutRepeats};
