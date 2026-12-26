'use strict';

// What rows, columns and cells take with them when they move: merges, shared formulas and page
// breaks.
//
// A change is {axis, start, removed, inserted, row}: at `start`, `removed` rows or columns go away
// and then `inserted` new ones come. With `row`, only the cells of that row move
const _ = require('../utils/under-dash');
const colCache = require('../utils/col-cache');
const Enums = require('./enums');
const Range = require('./range');
const lazy = require('../utils/lazy')({
  SharedFormula: () => require('../utils/shared-formula'),
});

const AXES = {
  row: {first: 'top', last: 'bottom', max: 1048576},
  column: {first: 'left', last: 'right', max: 16384},
};

const isMergeCell = cell => cell.type === Enums.ValueType.Merge;

// Where a range is after a change, or undefined if nothing is left. As in Excel, it gets smaller
// if a part goes away, and bigger if something comes in the middle
const spliceRange = (range, {axis, start, removed, inserted}) => {
  const {first, last, max} = AXES[axis];
  const end = start + removed;
  const move = inserted - removed;
  const from = range[first] < start ? range[first] : Math.max(range[first], end) + move;
  const to = range[last] >= end ? range[last] + move : Math.min(range[last], start - 1);
  if (from > to || from > max) return undefined;
  const {top, left, bottom, right} = range;
  return {top, left, bottom, right, [first]: from, [last]: Math.min(to, max)};
};

const isGone = (cell, {axis, start, removed, row}) =>
  (row === undefined || cell.row === row) &&
  cell[axis === 'row' ? 'row' : 'col'] >= start &&
  cell[axis === 'row' ? 'row' : 'col'] < start + removed;

const isTouched = (range, {axis, start, row}) =>
  range[AXES[axis].last] >= start && (row === undefined || (range.top <= row && range.bottom >= row));

// Takes away the merges that change, so that their cells can move. Gives a function that brings
// them back after that
const moveMerges = (worksheet, change) => {
  const before = Object.values(worksheet._merges).filter(Boolean);
  if (!before.some(range => isTouched(range, change))) return () => {};

  const {first} = AXES[change.axis];
  const areRows = change.axis === 'row' && change.row === undefined;
  const end = change.start + change.removed;
  const move = change.inserted - change.removed;
  const entries = before.map(range => {
    if (!isTouched(range, change)) return {range};
    // as most of them: all its rows go to another place, and it is the same there
    if (areRows && range.top >= end && range.bottom + move <= AXES.row.max && worksheet._liftMerge(range)) {
      return {range, isLifted: true};
    }
    const master = worksheet.getCell(range.top, range.left);
    // a merge of more rows cannot stay if the cells of only one of them move
    const isTorn = change.row !== undefined && range.top !== range.bottom;
    const place = isTorn ? undefined : spliceRange(range, change);
    const next = place && new Range(place);
    const isWhole = !!next && next.count === range.count && range[first] >= change.start + change.removed;
    const wide = worksheet._releaseMerge(range, master, isWhole);
    return {range: next, isMoved: true, isWhole, master, isMasterGone: isGone(master, change), wide};
  });

  return () => {
    worksheet._merges = {};
    entries.forEach(({range, isLifted, isMoved, isWhole, master, isMasterGone, wide}) => {
      if (!range) return;
      if (isLifted) {
        worksheet._putMerge(range, move);
        return;
      }
      if (!isMoved) {
        worksheet._merges[range.tl] = range;
        return;
      }
      if (isMasterGone) worksheet.getRow(range.top)._put(range.left, master);
      if (range.count > 1) worksheet._restoreMerge(range, master, {isWhole, wide, change});
    });
  };
};

const rangeOf = ref => (/^[A-Z]{1,3}\d{1,7}(:[A-Z]{1,3}\d{1,7})?$/.test(ref) ? new Range(ref) : undefined);

// a formula of its own for a cell that had a part in a shared one
const ownFormula = (cell, formula, from) => {
  const {model} = cell._val;
  model.formula = lazy.SharedFormula.slideFormula(formula, from, cell.address);
  model.sharedFormula = undefined;
};

// The cells of a shared formula know the address of the first one. Gives a function that puts
// them right after the change
const moveFormulas = (worksheet, change) => {
  if (!worksheet._hasSharedFormulas) return () => {};
  const masters = Object.create(null);
  const cells = [];
  worksheet._rows.forEach(row => {
    if (!row) return;
    row._eachFormula(cell => {
      const {model} = cell._val;
      if (model.formula) {
        const {address} = cell;
        masters[address] = {cell, formula: model.formula, address, isGone: isGone(cell, change)};
      }
      if ((model.sharedFormula || model.ref) && !isGone(cell, change)) cells.push(cell);
    });
  });
  return () => {
    cells.forEach(cell => {
      const {model} = cell._val;
      const range = rangeOf(model.ref);
      if (range && isTouched(range, change) && (change.row === undefined || range.top === range.bottom)) {
        const next = spliceRange(range, change);
        if (next) model.ref = model.ref.includes(':') ? new Range(next).range : new Range(next).tl;
      }
      const master = !model.formula && masters[model.sharedFormula];
      if (!master) return;
      cell._val._translatedFormula = undefined;
      if (master.isGone) ownFormula(cell, master.formula, master.address);
      else model.sharedFormula = master.cell.address;
    });
  };
};

// before the cells move. Gives what to do after that
const moveWithCells = (worksheet, change) => {
  const after = [moveMerges(worksheet, change), moveFormulas(worksheet, change)];
  return () => after.forEach(finish => finish());
};

// The first cell of a shared formula gets another value: the others keep theirs
const leaveShared = cell => {
  const {worksheet} = cell;
  const {model} = cell._val;
  const range = rangeOf(model.ref);
  if (!range || !worksheet._rowAt) return;
  for (let i = range.top; i <= range.bottom && i <= worksheet.rowCount; i++) {
    const row = worksheet._rowAt(i);
    if (row) {
      row._eachFormula(other => {
        if (other._val.model.sharedFormula === cell.address && !other._val.model.formula) {
          ownFormula(other, model.formula, cell.address);
        }
      });
    }
  }
};

// Those between columns are kept from the file. See ../xlsx/keep/follow.js
const movePageBreaks = (worksheet, {start, removed, inserted}) => {
  const breaks = worksheet.rowBreaks;
  if (!breaks || !breaks.length) return;
  _.each(breaks.splice(0), pageBreak => {
    if (pageBreak.id >= start + removed) pageBreak.id += inserted - removed;
    else if (pageBreak.id >= start) return;
    breaks.push(pageBreak);
  });
};

// True if there is no value, note or merge after the place of the change: nothing comes in the place of what
// goes away, and what is new pushes nothing. Many scripts empty a sheet and fill it again, so what is around
// the cells must stay. With `row` this is about that row only
const isAtEnd = (worksheet, {axis, start, removed, row: only}) => {
  const next = start + removed;
  const [top, left] = axis === 'row' ? [next, 1] : [1, next];
  const isFilled = row => {
    if (!row) return false;
    for (let i = left - 1; i < row._slots.length; i++) {
      if (row._isFilled(i) || (row._slots[i] && row._slots[i]._comment)) return true;
    }
    return false;
  };
  const rows = worksheet._rows;
  const [first, last] = only === undefined ? [top, AXES.row.max] : [only, only];
  for (let i = first - 1; i < Math.min(rows.length, last); i++) if (isFilled(rows[i])) return false;
  return !worksheet._mergeIndex.find({top: first, left, bottom: last, right: AXES.column.max});
};

// the value of a cell for a copy of its row `offset` rows below
const valueForCopy = (cell, offset) => {
  const {value} = cell;
  if (!value.shareType) return value;
  // a data table is one place in the sheet, and a copy has what it says
  if (value.shareType === 'dataTable') return value.result === undefined ? null : value.result;
  if (!value.formula) return value;
  // the first cell of a shared formula: only one can be that
  if (value.shareType !== 'array') return {formula: value.formula, result: value.result};
  const range = rangeOf(value.ref);
  if (!range) return value;
  const row = cell.row + offset;
  const [left, right] = [range.left, range.right].map(col => colCache.n2l(col) + row);
  return {...value, ref: value.ref.includes(':') ? `${left}:${right}` : left};
};

module.exports = {isAtEnd, isGone, isMergeCell, leaveShared, movePageBreaks, moveWithCells, valueForCopy, AXES};
