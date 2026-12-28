'use strict';

// The tables of a sheet when its rows or columns come or go. A table moves, gets bigger with what comes
// in the middle of it, and smaller with what goes away. Excel needs its header and one row of data, so
// `spliceTables` throws before anything has changed if one of them would be missing
const {ValueType} = require('./enums');
const lazy = require('../utils/lazy')({
  References: () => require('../utils/references'),
  SpliceReferences: () => require('../utils/splice-references'),
  MoveFormulas: () => require('./move-formulas'),
  TableReferences: () => require('../utils/table-references'),
  TableNames: () => require('./table-names'),
});

// a table that lost cells, or got new ones, and stays where it is. The model has it, for a copy of the sheet
const IS_EMPTIED = Symbol('emptied');

const areaOf = ({tableRef}) => {
  const ref = lazy.References.parse(`${tableRef || ''}`).refs[0];
  if (!ref || !ref.row || !ref.col) return undefined;
  const {row, col, endRow = row, endCol = col} = ref;
  return {top: row, left: col, bottom: endRow, right: endCol};
};

const isFree = (worksheet, row, left, right) => {
  const cells = worksheet.findRow(row);
  for (let c = left; cells && c <= right; c++) if (cells._isFilled(c - 1)) return false;
  return worksheet.getTables().every(({table}) => {
    const area = table && areaOf(table);
    return !area || area.top > row || area.bottom < row || area.left > right || area.right < left;
  });
};

// Where the table goes: {area, hasTotals}, or undefined if all of it goes away
const plan = (worksheet, {table}, area, change) => {
  const {axis, start, removed, inserted} = change;
  const {top, left, bottom, right} = area;
  const isRow = axis === 'row';
  const [first, last] = isRow ? [top, bottom] : [left, right];
  if (last < start) return {area, hasTotals: table.totalsRow};
  const fail = reason => {
    throw new Error(`Cannot ${removed ? 'remove' : 'insert'} ${axis}s at ${start}: ${reason}`);
  };
  if (last + inserted > lazy.References.MAX[axis])
    fail(`there is no space for the table ${table.name} at the end of the sheet`);
  const span = lazy.References.spliceSpan(first, last, change);
  if (!span) return undefined;
  if (!isRow) return {area: {...area, left: span[0], right: span[1]}, hasTotals: table.totalsRow};

  const next = {...area, top: span[0], bottom: span[1]};
  const until = start + removed - 1;
  const isGone = row => row >= start && row <= until;
  if (!removed || until < top) return {area: next, hasTotals: table.totalsRow};
  const help = `Remove the whole table, or call removeTable('${table.name}') before`;
  if (table.headerRow && isGone(top)) fail(`row ${top} is the header of the table ${table.name}. ${help}`);
  const hasTotals = table.totalsRow && !isGone(bottom);
  const firstData = top + (table.headerRow ? 1 : 0);
  const lastData = bottom - (table.totalsRow ? 1 : 0);
  if (isGone(firstData) && isGone(lastData)) {
    // the row that comes there is the empty one that such a table has
    if (hasTotals || !isFree(worksheet, until + 1, left, right)) {
      fail(`that is all the data of the table ${table.name}, and what comes there is not empty. ${help}`);
    }
    next.bottom = firstData;
  }
  return {area: next, hasTotals};
};

// the values of the cells in a row of the table
const readRow = (worksheet, row, {left, right}) => {
  const cells = worksheet.findRow(row);
  const values = cells ? cells.values : [];
  return Array.from({length: right - left + 1}, (_, j) => (values[left + j] === undefined ? null : values[left + j]));
};

// the names of the columns must be what their cells say
const TEXTS = [ValueType.String, ValueType.RichText, ValueType.Hyperlink];
const nameColumns = (worksheet, table, columns, {top, left}, isNew, setCell, isKept) => {
  const taken = new Set();
  columns.forEach((column, j) => column && !isNew(j) && taken.add(`${column.name}`.toLowerCase()));
  columns.forEach((column, j) => {
    if (!isNew(j)) return;
    const cell = table.headerRow ? worksheet.findCell(top, left + j) : undefined;
    let name = cell ? `${cell.text}` : '';
    if (!name && isKept) name = `${column.name}`;
    if (!name) {
      let n = 1;
      while (taken.has(`column${n}`)) n++;
      name = `Column${n}`;
    }
    name = lazy.TableNames.toUnique(name, taken);
    taken.add(name.toLowerCase());
    if (table.headerRow && !(cell && TEXTS.includes(cell.type) && cell.text === name)) setCell(top, left + j, name);
    if (!column || column.name !== name) columns[j] = {...column, name};
  });
};

// the formula for the total of a column, or undefined
const totalOf = (table, column) => {
  const {totalsRowFunction} = column;
  return totalsRowFunction && totalsRowFunction !== 'none' ? table.getFormula(column) : undefined;
};

// what the cells of the row of totals say now
const readTotals = (worksheet, table, columns, {bottom, left}, isNew) => {
  columns.forEach((column, j) => {
    if (!isNew(j)) return;
    const cell = worksheet.findCell(bottom, left + j);
    const {formula, value} = cell || {};
    if (formula && (formula === column.totalsRowFormula || formula === totalOf(table, column))) return;
    const next = {...column};
    ['totalsRowLabel', 'totalsRowFunction', 'totalsRowFormula', 'totalsRowResult'].forEach(key => delete next[key]);
    if (formula) Object.assign(next, {totalsRowFunction: 'custom', totalsRowFormula: formula});
    else if (value !== null && value !== undefined) next.totalsRowLabel = `${cell.text}`;
    columns[j] = next;
  });
};

// `change(formula)` for the formulas in the columns of a table
const changeColumns = (table, change) => {
  const {columns} = table.table || {};
  if (!columns) return;
  let changed;
  columns.forEach((column, j) => {
    ['calculatedColumnFormula', 'totalsRowFormula'].forEach(key => {
      const text = column[key];
      const next = typeof text === 'string' ? change(text) : text;
      if (next === text) return;
      if (!changed) changed = [...columns];
      changed[j] = {...changed[j], [key]: next};
    });
  });
  if (!changed) return;
  table._ownModel().columns = changed;
  // it knows its columns by their objects
  if (table._now) table._remember(table._now.area);
};

const eachTable = (workbook, callback) =>
  workbook.worksheets.forEach(worksheet =>
    worksheet.getTables().forEach(table => table.table && callback(table, worksheet))
  );

// The names, in small letters, of the tables that have other cells after a change of their sheet
const tablesOfCut = (worksheet, change) =>
  worksheet
    .getTables()
    .filter(({table}) => {
      const area = table && areaOf(table);
      if (!area) return false;
      const [first, last] = change.axis === 'row' ? [area.top, area.bottom] : [area.left, area.right];
      return lazy.SpliceReferences.isCut(first, last, change);
    })
    .map(({displayName}) => `${displayName}`.toLowerCase());

// With workbook.moveFormulas, for the tables of all the sheets: they have formulas that are in no cell,
// and those of addTable() have the rows too
const moveTableFormulas = (worksheet, change, isTail) => {
  const name = worksheet.workbook._keyOfSheet(worksheet);
  eachTable(worksheet.workbook, (table, sheet) => {
    table._isMoved = !table._now;
    // the tables of an emptied sheet get their cells again
    if (isTail && change.removed && sheet === worksheet) return;
    const splicer = lazy.SpliceReferences.cellSplicer(change, name, sheet === worksheet);
    changeColumns(table, text => {
      const formula = lazy.References.parse(text);
      const next = splicer.splice(formula);
      return next === formula ? text : next.text;
    });
  });
};

// `change(formula)` for the formulas of all the tables, whose cells have changed already, or not at all with `isLook`
const changeTableFormulas = (workbook, change, isLook) =>
  eachTable(workbook, table => {
    if (!isLook) table._isMoved = !table._now;
    changeColumns(table, change);
  });

const spliceList = (list, start, removed, added) => {
  if (added.length < 1000) {
    list.splice(start, removed, ...added);
    return list;
  }
  return list.slice(0, start).concat(added, list.slice(start + removed));
};

// The rows that addTable() got, or addRow(). They are written again on commit
const spliceRows = (worksheet, model, isRow, {area, next, net, start, replaced}) => {
  const {top, left, bottom, right} = area;
  const head = model.headerRow ? 1 : 0;
  const firstData = top + head;
  // the empty row of a table without data
  let rows = model.rows.length ? model.rows : [Array(right - left + 1).fill(null)];
  const [first, count] = isRow ? [firstData, rows.length] : [left, right - left + 1];
  const read = row => readRow(worksheet, row, next);

  const from = Math.max(net.start, first);
  const gone = Math.max(Math.min(net.start + net.removed, first + count) - from, 0);
  const isInside = net.start > (isRow ? top : left) && net.start <= (isRow ? bottom : right);
  const added = isInside ? net.inserted : 0;
  if (isRow) {
    for (let r = Math.max(start, first); r < start + replaced && r < first + count; r++) rows[r - first] = read(r);
    const values = Array.from({length: added}, (_, i) => read(net.start + i));
    if (gone || added) rows = spliceList(rows, from - first, gone, values);
    // what is left is the empty row
    if (gone === count && !added) rows = [];
  } else {
    rows.forEach((row, i) => {
      const values = read(next.top + head + i);
      const now = [...row];
      for (let c = Math.max(start, first); c < start + replaced && c <= right; c++) now[c - first] = values[c - first];
      if (gone || added) now.splice(from - first, gone, ...values.slice(from - first, from - first + added));
      rows[i] = now;
    });
  }
  model.rows = rows;
};

// `whole` is the change with the rows that only get other values, and `change` is without them (see
// netChange), or undefined. With `isTail` only empty cells move, and the tables stay.
// Gives what to do when the cells are in their new places
const spliceTables = (worksheet, whole, net, isTail, Cell) => {
  const change = isTail ? undefined : net;
  const keys = Object.keys(worksheet.tables);
  if (!keys.length) return undefined;
  const {axis, start} = whole;
  const isRow = axis === 'row';
  const replaced = Math.min(whole.removed, whole.inserted);
  // these have the first of the new values
  const isReplaced = place => place >= start && place < start + replaced;

  const plans = [];
  keys.forEach(key => {
    const table = worksheet.tables[key];
    if (!table || !table.table) return;
    const area = areaOf(table.table);
    if (!area || (isRow ? area.bottom : area.right) < start) return;
    const to = change ? plan(worksheet, table, area, change) : {area, hasTotals: table.table.totalsRow};
    plans.push({key, table, area, to});
  });
  if (!plans.length) return undefined;

  return () => {
    const {workbook} = worksheet;
    const losses = new Map();
    plans.forEach(({key, table, area, to}) => {
      const displayName = `${table.displayName}`.toLowerCase();
      if (!to) {
        losses.set(displayName, undefined);
        worksheet.removeTable(key);
        return;
      }
      const model = table._ownModel();
      if (isTail) model[IS_EMPTIED] = true;
      const {area: next, hasTotals} = to;
      const {top, left, right} = area;
      let {columns} = model;
      const own = change || {start, removed: 0, inserted: 0};
      const newColumns = new Set();
      if (!isRow) {
        const isInside = own.inserted && own.start > left && own.start <= right;
        const from = Math.max(own.start, left);
        const gone = Math.max(Math.min(own.start + own.removed - 1, right) - from + 1, 0);
        const added = isInside ? own.inserted : 0;
        if (gone) {
          const names = columns.map(({name}) => `${name}`);
          const lower = names.map(name => name.toLowerCase());
          workbook._rememberLoss(table, names.slice(from - left, from - left + gone));
          const lost = new Set(lower.slice(from - left, from - left + gone));
          losses.set(displayName, [{names, before: new Map(lower.map((name, j) => [name, j])), lost}]);
        }
        if (gone || added) {
          const hasButtons = columns.every(column => column.filterButton);
          const fresh = Array.from({length: added}, () => (hasButtons ? {filterButton: true} : {}));
          columns = spliceList(columns, from - left, gone, fresh);
          for (let j = 0; j < added; j++) newColumns.add(from - left + j);
        }
        for (let c = Math.max(start, left); c < start + replaced && c <= right; c++) newColumns.add(c - left);
      }
      const hasNewHeader = isRow && model.headerRow && isReplaced(top);
      const hasNewTotals = isRow && hasTotals && isReplaced(area.bottom);
      if (hasNewHeader || newColumns.size) {
        const setCell = (row, col, value) => {
          worksheet.getCell(row, col).value = value;
        };
        nameColumns(worksheet, model, columns, next, j => hasNewHeader || newColumns.has(j), setCell);
      }
      if (hasNewTotals || (hasTotals && newColumns.size)) {
        readTotals(worksheet, table, columns, next, j => hasNewTotals || newColumns.has(j));
      }
      model.columns = columns;
      model.totalsRow = hasTotals;
      if (model.rows && !table._now) spliceRows(worksheet, model, isRow, {area, next, net: own, start, replaced});
      table._setArea(next);
    });
    if (!losses.size) return;
    const drop = formula => lazy.TableReferences.dropTableReferences(formula, losses);
    if (workbook.moveFormulas) {
      lazy.MoveFormulas.loseTables(workbook, drop, Cell);
      eachTable(workbook, table => changeColumns(table, drop));
    } else {
      // a table cannot have formulas about columns that it does not have
      plans.forEach(({table, to}) => to && changeColumns(table, drop));
    }
  };
};

// Before a file is written: Excel repairs one where the header of a table does not have the names of its
// columns. If the sheet was emptied, the names are what the user has written there since, and a cell that
// is still empty gets the old one. The same for the totals. Only the file gets these values: what `undos` has
// after it, called from the last to the first, gives the user the same cells again
const settleTables = (worksheet, undos) => {
  const setCell = (row, col, value) => {
    const cell = worksheet.findCell(row, col);
    if (cell) {
      const {_val, _raw} = cell;
      undos.push(() => Object.assign(cell, {_val, _raw}));
      // not `cell.value` for what was there: other cells can share its formula
      Object.assign(cell, {_val: undefined, _raw: null});
      cell.value = value;
      return;
    }
    const rows = worksheet._rows;
    const own = rows[row - 1];
    const count = own ? own._slots.length : rows.length;
    undos.push(() => {
      if (own) {
        own._slots[col - 1] = undefined;
        own._slots.length = count;
      } else {
        rows[row - 1] = undefined;
        rows.length = count;
      }
    });
    worksheet.getCell(row, col).value = value;
  };
  worksheet.getTables().forEach(table => {
    // nobody has looked at it, so it is as in its file
    if (table._model) return;
    const model = table.table;
    const area = model && model[IS_EMPTIED] && areaOf(model);
    if (!area) return;
    const columns = [...model.columns];
    if (model.headerRow) nameColumns(worksheet, model, columns, area, () => true, setCell, true);
    if (model.totalsRow) {
      const isEmpty = j => {
        const cell = worksheet.findCell(area.bottom, area.left + j);
        return !cell || cell.value === null || cell.value === undefined;
      };
      columns.forEach((column, j) => {
        if (!isEmpty(j)) return;
        const formula = totalOf(table, column);
        const value = formula ? {formula} : column.totalsRowLabel;
        if (value) setCell(area.bottom, area.left + j, value);
      });
      readTotals(worksheet, table, columns, area, j => !isEmpty(j));
    }
    table._setColumns(columns);
  });
};

module.exports = {spliceTables, tablesOfCut, moveTableFormulas, changeTableFormulas, settleTables};
