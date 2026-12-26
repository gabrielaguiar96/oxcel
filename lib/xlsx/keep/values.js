// The value of a cell as a text, to know if it is still the same
const valueText = value => {
  if (value === null || value === undefined) return '';
  if (typeof value !== 'object') return `${(typeof value)[0]}${value}`;
  if (value instanceof Date) return `d${value.getTime()}`;
  if (value.formula || value.sharedFormula) {
    return value.result === undefined ? `f${value.formula || value.sharedFormula}` : valueText(value.result);
  }
  return `o${JSON.stringify(value)}`;
};

module.exports = {valueText};
