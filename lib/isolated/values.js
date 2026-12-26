// The values of cells for an import: a number, a text, true or false, a date, an error or nothing

const textOf = value => (value && value.richText ? value.richText.map(({text}) => text).join('') : value);

const isFormula = value => value.formula !== undefined || value.sharedFormula !== undefined;

// null for a hole too, so that every column has something
const toPlain = value => {
  if (value === undefined || value === null) return null;
  if (typeof value !== 'object' || value instanceof Date) return value;
  if (isFormula(value)) return toPlain(value.result);
  // not a text: '#N/A' could be one that somebody wrote
  if (value.error !== undefined) return {error: value.error};
  if (value.richText) return textOf(value);
  if (value.hyperlink !== undefined) return toPlain(textOf(value.text));
  return null;
};

// 1 for a formula whose result is not in the file: the program that wrote it did not calculate
const countFormulas = value => (value && isFormula(value) && (value.result === undefined || value.result === null) ? 1 : 0);

module.exports = {toPlain, countFormulas};
