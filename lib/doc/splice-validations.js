// What the validations of a sheet are after its rows or columns came or went. See data-validations.js
const colCache = require('../utils/col-cache');
const References = require('../utils/references');
const SpliceReferences = require('../utils/splice-references');
const {parseCorner, parseAreas, isCell, rangeOf, origins, originOf, setOrigin, piecesOf} = require('./data-validations');

// A model with an entry for each cell has no more cells than this after a change
const MAX_CELLS = 200000;

const toReference = area => References.parse(rangeOf(area)).refs[0];
const toArea = ({row, col, endRow, endCol}) => ({top: row, left: col, bottom: endRow, right: endCol});
const toBase = ({top, left}) => ({row: top, column: left});

// The formulas of a rule that have a reference, each at its place in the list
const parseFormulae = ({formulae} = {}) => {
  const parsed = (Array.isArray(formulae) ? formulae : []).map(formula => {
    const own = typeof formula === 'string' ? References.parse(formula) : undefined;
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
    this.first = parsed.map(formula => formula && SpliceReferences.shiftFormula(formula, rows, columns));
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
    const where = {areas, base: toBase(area), sheet, isOwn};
    const parts = SpliceReferences.splitAreas(formulae.filter(Boolean), change, where);
    return parts ? parts.map(([own]) => this.partOf(own)) : [this];
  }

  partOf(own) {
    const {area, formulae} = this;
    const part = Object.assign(Object.create(Piece.prototype), this);
    Object.assign(part, {area: own, ref: toReference(own), isMoved: true});
    const [rows, columns] = [own.top - area.top, own.left - area.left];
    const {shiftFormula} = SpliceReferences;
    if (formulae) part.formulae = formulae.map(formula => formula && shiftFormula(formula, rows, columns));
    return part;
  }

  // Takes the cells of `part`, if they are in the next row and the formulas are right for them too
  addRow({area, formulae}) {
    const {top, left, bottom, right} = this.area;
    if (area.top !== bottom + 1 || area.left !== left || area.right !== right) return false;
    const isSame = (formula, i) =>
      !formula || SpliceReferences.shiftFormula(this.formulae[i], area.top - top, 0).text === formula.text;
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
      const next = SpliceReferences.splicePlace(ref, change);
      if (!next) return false;
      if (next !== ref) {
        this.ref = next;
        this.area = toArea(next);
        this.isMoved = true;
      }
    }
    if (this.formulae) {
      const rule = {areas: [area], base: toBase(area), nextBase: toBase(this.area), sheet, isOwn};
      this.formulae = this.formulae.map(
        formula => formula && SpliceReferences.spliceRuleFormula(formula, change, rule)
      );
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
  const {spliceParts} = SpliceReferences;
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

module.exports = {spliceModel};
