/* eslint-disable max-classes-per-file */
// The validations of a sheet are a plain object, address => rule. A rule for many cells is there
// once, under its range ('A2:A1048576'): with one entry for each cell, a file of 5 KB would need
// gigabytes. `find` and the model itself look for a cell in the ranges too.
const _ = require('../utils/under-dash');
const colCache = require('../utils/col-cache');
const {parse} = require('../utils/references');
const {
  addChange,
  splicePlace,
  spliceRuleFormula,
  splitAreas,
  spliceParts,
  shiftFormula,
} = require('../utils/splice-references');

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

const rangeOf = ({top, left, bottom, right}) => {
  const tl = colCache.encodeAddress(top, left);
  return top === bottom && left === right ? tl : `${tl}:${colCache.encodeAddress(bottom, right)}`;
};

// rule of a file => {row, col, sqref, formulae}. A relative formula belongs to the first cell of
// the range in the file, and each cell of the range has the same rule
const origins = new WeakMap();

const originOf = rule => {
  const origin = origins.get(rule);
  // the user may have changed the rule since
  return origin && _.isEqual(origin.formulae, rule.formulae) ? origin : undefined;
};

const setOrigin = (rule, areas) => {
  const [{top: row, left: col}] = areas;
  origins.set(rule, {row, col, sqref: areas.map(rangeOf).join(' '), formulae: [...rule.formulae]});
};

// (col, row) => one number
const ROW_STEP = 2 ** 21;

// Makes rectangles of cells with the same `group`. `cells` are {row, col, group}, and the last one of
// a place wins. Gives them in order too, first down and then to the right
const piecesOf = cells => {
  const places = new Map();
  cells.forEach(cell => places.set((cell.col * ROW_STEP) + cell.row, cell));
  const at = (row, col) => places.get((col * ROW_STEP) + row);
  const sorted = [...places.values()].sort((a, b) =>
    a.col === b.col ? a.row - b.row : _.strcmp(colCache.n2l(a.col), colCache.n2l(b.col))
  );
  const isFree = (row, col, group) => {
    const cell = at(row, col);
    return !!cell && !cell.marked && cell.group === group;
  };
  const pieces = [];
  sorted.forEach(({row, col, group, marked}) => {
    if (marked) return;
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
    for (let i = row; i <= bottom; i++) {
      for (let j = col; j <= right; j++) at(i, j).marked = true;
    }
    pieces.push({top: row, left: col, bottom, right, group});
  });
  return {sorted, pieces};
};

// A model with an entry for each cell has no more cells than this after a change
const MAX_CELLS = 200000;

const toReference = area => parse(rangeOf(area)).refs[0];
const toArea = ({row, col, endRow, endCol}) => ({top: row, left: col, bottom: endRow, right: endCol});
const toBase = ({top, left}) => ({row: top, column: left});

// The formulas of a rule that have a reference, each at its place in the list
const parseFormulae = ({formulae} = {}) => {
  const parsed = (Array.isArray(formulae) ? formulae : []).map(formula => {
    const own = typeof formula === 'string' ? parse(formula) : undefined;
    return own && own.refs.length ? own : undefined;
  });
  return parsed.some(Boolean) ? parsed : undefined;
};

// the index of the first number that is not below `value`
const indexFrom = (numbers, value) => {
  let [from, to] = [0, numbers.length];
  while (from < to) {
    const middle = Math.floor((from + to) / 2);
    if (numbers[middle] < value) from = middle + 1;
    else to = middle;
  }
  return from;
};

// A place with a rule, that goes through changes one by one
class Piece {
  constructor(area, rule) {
    this.rule = rule;
    this.area = area;
    this.ref = toReference(area);
    const parsed = parseFormulae(rule);
    if (!parsed) return;
    this.isRelative = parsed.some(formula => formula && formula.isRelative);
    const origin = this.isRelative && originOf(rule);
    const [rows, columns] = origin ? [area.top - origin.row, area.left - origin.col] : [0, 0];
    this.first = parsed.map(formula => formula && shiftFormula(formula, rows, columns));
    this.formulae = this.first;
  }

  get areas() {
    return [this.area];
  }

  // the parts that need other formulas after a change, or only this one
  split({change, sheet, isOwn}) {
    const {area, areas, formulae} = this;
    const isOneCell = area.top === area.bottom && area.left === area.right;
    if (isOneCell || !formulae || !this.isRelative) return [this];
    const parts = splitAreas(formulae.filter(Boolean), change, {areas, base: toBase(area), sheet, isOwn});
    return parts ? parts.map(([own]) => this.partOf(own)) : [this];
  }

  partOf(own) {
    const {area, formulae} = this;
    const part = Object.assign(Object.create(Piece.prototype), this);
    Object.assign(part, {area: own, ref: toReference(own), isMoved: true});
    const [rows, columns] = [own.top - area.top, own.left - area.left];
    if (formulae) part.formulae = formulae.map(formula => formula && shiftFormula(formula, rows, columns));
    return part;
  }

  // Takes the cells of `part`, if they are in the next row and the formulas are right for them too
  addRow({area, formulae}) {
    const {top, left, bottom, right} = this.area;
    if (area.top !== bottom + 1 || area.left !== left || area.right !== right) return false;
    const isSame = (formula, i) =>
      !formula || shiftFormula(this.formulae[i], area.top - top, 0).text === formula.text;
    if (formulae && !formulae.every(isSame)) return false;
    this.area = {...this.area, bottom: area.bottom};
    this.ref = toReference(this.area);
    return true;
  }

  // Cells moved in some rows: `rows` are the numbers of these in order, and `byRow` has the changes of each. The part of
  // such a row leaves the others
  splitRows(rows, byRow) {
    const {top, bottom} = this.area;
    const parts = [];
    let next = top;
    const cut = (first, last) => this.partOf({...this.area, top: first, bottom: last});
    for (let i = indexFrom(rows, top); i < rows.length && rows[i] <= bottom; i++) {
      const row = rows[i];
      const part = cut(row, row);
      const {ref, formulae} = part;
      const isLeft = byRow.get(row).every(entry => part.change(entry));
      const isSame = part.ref === ref && !(formulae && formulae.some((formula, k) => formula !== part.formulae[k]));
      if (!isLeft || !isSame) {
        if (next < row) parts.push(cut(next, row - 1));
        const last = parts[parts.length - 1];
        if (isLeft && !(last && last.addRow(part))) parts.push(part);
        next = row + 1;
      }
    }
    if (next === top) return [this];
    if (next <= bottom) parts.push(cut(next, bottom));
    return parts;
  }

  // false if nothing is left
  change({change, sheet, isOwn}) {
    const {area, ref} = this;
    if (isOwn && !change.isTail) {
      const next = splicePlace(ref, change);
      if (!next) return false;
      if (next !== ref) {
        this.ref = next;
        this.area = toArea(next);
        this.isMoved = true;
      }
    }
    if (this.formulae) {
      const rule = {areas: [area], base: toBase(area), nextBase: toBase(this.area), sheet, isOwn};
      this.formulae = this.formulae.map(formula => formula && spliceRuleFormula(formula, change, rule));
    }
    return true;
  }

  get isChanged() {
    return !!this.formulae && this.formulae.some((formula, i) => formula !== this.first[i]);
  }

  // the rule for the new place. The old one may be in another sheet too, so it does not change
  makeRule() {
    const {rule, formulae, area} = this;
    if (!formulae || !(this.isChanged || (this.isMoved && this.isRelative))) return rule;
    const next = {...rule, formulae: rule.formulae.map((formula, i) => (formulae[i] ? formulae[i].text : formula))};
    if (this.isRelative) setOrigin(next, [area]);
    return next;
  }
}

// The changes in lists for `spliceParts`, and between them those of the cells of one row, for `splitRows`: there can be one
// for each row
const runsOf = changes => {
  const runs = [];
  changes.forEach(entry => {
    const {row} = entry.change;
    let run = runs[runs.length - 1];
    if (!run || !run.byRow !== (row === undefined)) {
      run = row === undefined ? {list: []} : {byRow: new Map()};
      runs.push(run);
    }
    if (row === undefined) run.list.push(entry);
    else if (run.byRow.has(row)) run.byRow.get(row).push(entry);
    else run.byRow.set(row, [entry]);
  });
  runs.forEach(run => {
    if (run.byRow) run.rows = [...run.byRow.keys()].sort((a, b) => a - b);
  });
  return runs;
};

// The model after some changes, or the same one. A change is {change, sheet, isOwn}, see
// spliceRuleFormula
const spliceModel = (model, changes, warn) => {
  const cells = [];
  const groups = new Map();
  const texts = new Map();
  const groupOf = rule => {
    let group = groups.get(rule);
    if (!group) {
      // the user may have made one for each cell
      const text = rule ? JSON.stringify([rule, originOf(rule)]) : '';
      group = texts.get(text) || {rule};
      if (group.rule !== rule) group.isShared = true;
      texts.set(text, group);
      groups.set(rule, group);
    }
    return group;
  };
  const pieces = [];
  const others = [];
  Object.keys(model).forEach(key => {
    const rule = model[key];
    if (isCell(key)) {
      const place = parseCorner(key);
      if (place) cells.push({...place, group: groupOf(rule)});
      return;
    }
    const areas = parseAreas(key);
    if (!areas.length || areas.includes(undefined)) others.push(key);
    else areas.forEach(area => pieces.push(new Piece(area, rule)));
  });
  piecesOf(cells).pieces.forEach(({group, ...area}) => {
    const piece = new Piece(area, group.rule);
    piece.group = group;
    pieces.push(piece);
  });

  let isSame = true;
  const runs = runsOf(changes);
  const ways = {split: (piece, entry) => piece.split(entry), splice: (piece, entry) => piece.change(entry) && piece};
  const left = pieces.flatMap(piece => {
    const parts = runs.reduce(
      (all, {rows, list, byRow}) =>
        rows ? all.flatMap(part => part.splitRows(rows, byRow)) : spliceParts(all, list, warn, ways),
      [piece]
    );
    if (parts.length !== 1 || parts[0].isMoved || parts[0].isChanged) isSame = false;
    return parts;
  });
  if (isSame) return model;

  const next = new Map();
  const put = (key, rule) => {
    // of two in the same place the last one counts, and the order is a part of the model
    next.delete(key);
    next.set(key, rule);
  };
  others.forEach(key => put(key, model[key]));
  let count = 0;
  left.forEach(piece => {
    const {area, group} = piece;
    const rule = piece.makeRule();
    const {top, left: first, bottom, right} = area;
    if (group) count += (bottom - top + 1) * (right - first + 1);
    // a hole is always one for each cell
    if (!group || (rule && count > MAX_CELLS)) {
      put(rangeOf(area), rule);
      return;
    }
    const origin = rule && group.isShared && originOf(rule);
    for (let col = first; col <= right; col++) {
      for (let row = top; row <= bottom; row++) {
        let own = rule;
        if (rule && group.isShared) {
          own = {...rule};
          if (origin) origins.set(own, origin);
        }
        put(colCache.encodeAddress(row, col), own);
      }
    }
  });
  const result = {};
  next.forEach((rule, key) => {
    result[key] = rule;
  });
  return result;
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
      this.model = spliceModel(this._model, changes, this.warn);
    }
    return this._model;
  }

  set model(value) {
    this._changes = undefined;
    this._model = value && Object.keys(value).some(isRange) ? withRanges(value) : value;
  }

  // Rows or columns of a sheet came or went. `isOwn` is true for the sheet of these rules. The work is
  // done when somebody asks for the rules: there can be one for each cell, and one change for each row
  splice(change, sheet, isOwn) {
    if (!this._changes) {
      if (!Object.keys(this._model || {}).length) return;
      this._changes = [];
    }
    addChange(this._changes, {change, sheet, isOwn});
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
DataValidations.parseArea = parseArea;
DataValidations.parseAreas = parseAreas;
DataValidations.withRanges = withRanges;
DataValidations.rangeOf = rangeOf;
DataValidations.originOf = originOf;
DataValidations.setOrigin = setOrigin;
DataValidations.piecesOf = piecesOf;
DataValidations.changeFormulae = changeFormulae;

module.exports = DataValidations;
