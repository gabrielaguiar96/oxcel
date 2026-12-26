// The validations of a sheet are a plain object, address => rule. A rule for many cells is there
// once, under its range ('A2:A1048576'): with one entry for each cell, a file of 5 KB would need
// gigabytes. `find` and the model itself look for a cell in the ranges too.
const MAX_ROW = 1048576;
const MAX_COL = 16384;

const CORNER = /^\$?([A-Z]{1,3})?(?:\$?([1-9]\d{0,6}))?$/;
const CELL = /^[A-Z]{1,3}[1-9]\d{0,6}$/;

const parseCorner = text => {
  const [, letters, digits] = CORNER.exec(text) || [];
  if (!letters && !digits) return undefined;
  const corner = {};
  if (letters) {
    corner.col = 0;
    for (let i = 0; i < letters.length; i++) corner.col = (corner.col * 26) + (letters.charCodeAt(i) - 64);
  }
  if (digits) corner.row = +digits;
  return corner.col > MAX_COL || corner.row > MAX_ROW ? undefined : corner;
};

// 'B2', 'A1:B2', 'A:B' or '1:2' => {top, left, bottom, right}. Undefined for anything else
const parseArea = text => {
  const corners = text.toUpperCase().split(':').map(parseCorner);
  if (corners.length > 2 || corners.includes(undefined)) return undefined;
  const [a, b = a] = corners;
  if (!a.col !== !b.col || !a.row !== !b.row) return undefined;
  if (corners.length === 1 && !(a.col && a.row)) return undefined;
  const {col: aCol = 1, row: aRow = 1} = a;
  const {col: bCol = MAX_COL, row: bRow = MAX_ROW} = b;
  return {
    top: Math.min(aRow, bRow),
    left: Math.min(aCol, bCol),
    bottom: Math.max(aRow, bRow),
    right: Math.max(aCol, bCol),
  };
};

// the areas in a list with spaces between them. What is not an area is undefined
const parseAreas = text =>
  text
    .split(/\s+/)
    .filter(Boolean)
    .map(parseArea);

const isRange = key => typeof key === 'string' && /[:\s]/.test(key);
const isCell = key => typeof key === 'string' && CELL.test(key);
const has = (object, key) => Object.prototype.hasOwnProperty.call(object, key);

const ranged = new WeakSet();

// The same model, but it also answers for the cells in its ranges. `model` gets all the changes
const withRanges = model => {
  if (ranged.has(model)) return model;

  let ranges = [];
  const addRange = key => {
    parseAreas(key).forEach(area => area && ranges.push({key, area}));
  };
  Object.keys(model)
    .filter(isRange)
    .forEach(addRange);

  // the range with this cell, if the cell has no entry of its own. The last one wins
  const rangeOf = address => {
    if (!ranges.length || !isCell(address) || has(model, address)) return undefined;
    const {row, col} = parseCorner(address) || {};
    for (let i = ranges.length - 1; i >= 0; i--) {
      const {key, area} = ranges[i];
      if (row >= area.top && row <= area.bottom && col >= area.left && col <= area.right) return key;
    }
    return undefined;
  };

  const proxy = new Proxy(model, {
    has: (target, key) => key in target || rangeOf(key) !== undefined,
    get(target, key) {
      const range = rangeOf(key);
      return target[range === undefined ? key : range];
    },
    set(target, key, value) {
      if (isRange(key) && !has(target, key)) addRange(key);
      target[key] = value;
      return true;
    },
    deleteProperty(target, key) {
      delete target[key];
      if (isRange(key)) ranges = ranges.filter(range => range.key !== key);
      // the range has a hole now
      else if (rangeOf(key) !== undefined) target[key] = undefined;
      return true;
    },
  });
  ranged.add(proxy);
  return proxy;
};

class DataValidations {
  constructor(model) {
    this.model = model || {};
  }

  get model() {
    return this._model;
  }

  set model(value) {
    this._model = value && Object.keys(value).some(isRange) ? withRanges(value) : value;
  }

  add(address, validation) {
    if (isRange(address)) this._model = withRanges(this._model);
    return (this.model[address] = validation);
  }

  find(address) {
    return this.model[address];
  }

  remove(address) {
    this.model[address] = undefined;
  }
}

DataValidations.MAX_ROW = MAX_ROW;
DataValidations.MAX_COL = MAX_COL;
DataValidations.isRange = isRange;
DataValidations.parseArea = parseArea;
DataValidations.parseAreas = parseAreas;
DataValidations.withRanges = withRanges;

module.exports = DataValidations;
