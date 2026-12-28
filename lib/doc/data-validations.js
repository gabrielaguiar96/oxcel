/* eslint-disable max-classes-per-file */
// The validations of a sheet are a plain object, address => rule. A rule for many cells is there
// once, under its range ('A2:A1048576'): with one entry for each cell, a file of 5 KB would need
// gigabytes. `find` and the model itself look for a cell in the ranges too.
const Hidden = require('../utils/hidden');
const lazy = require('../utils/lazy')({
  _: () => require('../utils/under-dash'),
  colCache: () => require('../utils/col-cache'),
  SpliceValidations: () => require('./splice-validations'),
  SpliceReferences: () => require('../utils/splice-references'),
});

const MAX_ROW = 1048576;
const MAX_COL = 16384;

const CORNER = /^\$?([A-Z]{1,3})?(?:\$?([1-9]\d{0,6}))?$/;
const CELL = /^[A-Z]{1,3}[1-9]\d{0,6}$/;

// 'B2', as most are
const parseCell = text => {
  let row = 0;
  let col = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c > 64 && c < 91 && !row) col = (col * 26) + (c - 64);
    else if (c > 47 && c < 58 && col && (row || c > 48)) row = (row * 10) + (c - 48);
    else return undefined;
  }
  return row && col <= MAX_COL && row <= MAX_ROW ? {top: row, left: col, bottom: row, right: col} : undefined;
};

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
  // almost all of them
  const at = text.indexOf(':');
  const first = parseCell(at < 0 ? text : text.slice(0, at));
  const last = first && at >= 0 ? parseCell(text.slice(at + 1)) : first;
  if (last && first.top <= last.top && first.left <= last.left) {
    return {top: first.top, left: first.left, bottom: last.bottom, right: last.right};
  }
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
const parseAreas = text => {
  const cell = parseCell(text);
  return cell
    ? [cell]
    : text
        .split(/\s+/)
        .filter(Boolean)
        .map(parseArea);
};

const isRange = key => typeof key === 'string' && /[:\s]/.test(key);
// The same for all the keys of a model. Almost all are like 'A1', and a look at each character takes less time
const isAnyRange = keys => {
  for (const key of keys) {
    for (let i = 0; i < key.length; i++) {
      const c = key.charCodeAt(i);
      if ((c === 58 || c < 33 || c > 126) && isRange(key)) return true;
    }
  }
  return false;
};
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

const rangeOf = ({top, left, bottom, right}) => {
  const tl = lazy.colCache.encodeAddress(top, left);
  return top === bottom && left === right ? tl : `${tl}:${lazy.colCache.encodeAddress(bottom, right)}`;
};

// rule of a file => {row, col, sqref, formulae}. A relative formula belongs to the first cell of
// the range in the file, and each cell of the range has the same rule
const origins = new Hidden('origin');

const originOf = rule => {
  const origin = origins.get(rule);
  // the user may have changed the rule since
  if (!origin || !lazy._.isEqual(origin.formulae, rule.formulae)) return undefined;
  if (origin.areas) {
    origin.sqref = origin.areas.map(rangeOf).join(' ');
    origin.areas = undefined;
  }
  return origin;
};

// A number, a list of texts or an absolute reference is the same in each cell. A list that is too long is only good
// if it comes from a file, so that one needs its origin
const FIXED = /^(?:"[^"]{0,200}"|\$[A-Z]{1,3}\$\d+(?::\$[A-Z]{1,3}\$\d+)?)$/;
const isFixed = formula => typeof formula !== 'string' || FIXED.test(formula);

const setOrigin = (rule, areas) => {
  // nobody needs it, and a sheet may have thousands
  if (areas.length === 1 && rule.formulae.every(isFixed)) return;
  const [{top: row, left: col}] = areas;
  // `sqref` when somebody asks: a sheet may have thousands
  origins.set(rule, {row, col, sqref: undefined, areas, formulae: [...rule.formulae]});
};

// (col, row) => one number
const ROW_STEP = 2 ** 21;

// Makes rectangles of cells with the same `group`. `cells` are {row, col, group}, and the last one of
// a place wins. Gives them in order too, first down and then to the right
// `areAlone`: they are all in different places, with different groups
const piecesOf = (cells, areAlone) => {
  const compare = (a, b) =>
    a.col === b.col ? a.row - b.row : lazy._.strcmp(lazy.colCache.n2l(a.col), lazy.colCache.n2l(b.col));
  const places = areAlone ? undefined : new Map();
  if (places) cells.forEach(cell => places.set((cell.col * ROW_STEP) + cell.row, cell));
  const at = (row, col) => places.get((col * ROW_STEP) + row);
  const sorted = areAlone ? cells : [...places.values()];
  // most are in order already
  if (sorted.some((cell, i) => i > 0 && compare(sorted[i - 1], cell) > 0)) sorted.sort(compare);
  const isFree = (row, col, group) => {
    const cell = at(row, col);
    return !!cell && !cell.marked && cell.group === group;
  };
  const pieces = [];
  if (areAlone) {
    sorted.forEach(({row, col, group}) => pieces.push({top: row, left: col, bottom: row, right: col, group}));
    return {sorted, pieces};
  }
  sorted.forEach(cell => {
    if (cell.marked) return;
    const {row, col, group} = cell;
    let bottom = row;
    while (isFree(bottom + 1, col, group)) bottom++;
    const isFreeColumn = other => {
      for (let i = row; i <= bottom; i++) {
        if (!isFree(i, other, group)) return false;
      }
      return true;
    };
    let right = col;
    while (isFreeColumn(right + 1)) right++;
    if (bottom > row || right > col) {
      for (let i = row; i <= bottom; i++) {
        for (let j = col; j <= right; j++) at(i, j).marked = true;
      }
    }
    pieces.push({top: row, left: col, bottom, right, group});
  });
  return {sorted, pieces};
};

// The model with `change(formula)` for each formula, or the same one. A rule for many cells stays one rule
const changeFormulae = (model, change) => {
  const rules = new Map();
  const changeRule = rule => {
    if (!rule || !Array.isArray(rule.formulae)) return rule;
    const formulae = rule.formulae.map(change);
    if (formulae.every((formula, i) => formula === rule.formulae[i])) return rule;
    const next = {...rule, formulae};
    const origin = originOf(rule);
    if (origin) origins.set(next, {...origin, formulae: [...formulae]});
    return next;
  };
  const result = {};
  let isSame = true;
  Object.keys(model).forEach(key => {
    const rule = model[key];
    if (!rules.has(rule)) rules.set(rule, changeRule(rule));
    result[key] = rules.get(rule);
    if (result[key] !== rule) isSame = false;
  });
  return isSame ? model : result;
};

class DataValidations {
  constructor(model) {
    this.model = model || {};
  }

  get model() {
    if (this._changes) {
      const changes = this._changes;
      this._changes = undefined;
      this.model = lazy.SpliceValidations.spliceModel(this._model, changes, this.warn);
    }
    // not before: a sheet may have thousands, and most programs that read it do not ask
    if (this._isNew) {
      this._isNew = false;
      if (this._model && isAnyRange(Object.keys(this._model))) this._model = withRanges(this._model);
    }
    return this._model;
  }

  set model(value) {
    this._changes = undefined;
    this._model = value;
    this._isNew = true;
  }

  // Rows or columns of a sheet came or went. `isOwn` is true for the sheet of these rules. The work is
  // done when somebody asks for the rules: there can be one for each cell, and one change for each row
  splice(change, sheet, isOwn) {
    if (!this._changes) {
      if (!Object.keys(this.model || {}).length) return;
      this._changes = [];
    }
    lazy.SpliceReferences.addChange(this._changes, {change, sheet, isOwn});
  }

  add(address, validation) {
    const {model} = this;
    if (isRange(address)) this._model = withRanges(model);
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
DataValidations.parseCell = parseCell;
DataValidations.parseArea = parseArea;
DataValidations.parseAreas = parseAreas;
DataValidations.withRanges = withRanges;
DataValidations.rangeOf = rangeOf;
DataValidations.originOf = originOf;
DataValidations.setOrigin = setOrigin;
DataValidations.piecesOf = piecesOf;
DataValidations.changeFormulae = changeFormulae;
DataValidations.parseCorner = parseCorner;
DataValidations.isCell = isCell;
DataValidations.origins = origins;

module.exports = DataValidations;
