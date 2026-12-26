'use strict';

// With `workbook.moveFormulas`: the formulas in the cells of all the sheets still mean the same cells
// after the rows or columns of one came or went
const {parse} = require('../utils/references');
const {spliceCellFormula, isSameForAll, losesCells, pointsTo} = require('../utils/splice-references');
const {slideFormula} = require('../utils/shared-formula');
const {dropTableReferences} = require('../utils/table-references');
const Enums = require('./enums');

const isFormula = cell => cell._val !== undefined && cell._val.type === Enums.ValueType.Formula;

const eachRow = (worksheet, callback) => worksheet._rows.forEach(row => row && callback(row));

// A shared formula is one text for many cells. If the change is not the same for all of them, each gets
// a formula of its own. This comes before the cells move
const splitShared = (worksheet, change, sheet, isOwn) => {
  const rows = worksheet._rows;
  if (!worksheet._hasSharedFormulas) return;
  const groups = new Map();
  rows.forEach(row => {
    if (!row) return;
    row._eachFormula(cell => {
      const {model} = cell._val;
      const master = model.formula ? model.shareType === 'shared' && cell.address : model.sharedFormula;
      if (!master) return;
      const {row: r, col: c} = cell;
      let group = groups.get(master);
      if (!group) groups.set(master, (group = {cells: [], top: r, left: c, bottom: r, right: c}));
      if (model.formula) group.master = cell;
      group.cells.push(cell);
      group.top = Math.min(group.top, r);
      group.left = Math.min(group.left, c);
      group.bottom = Math.max(group.bottom, r);
      group.right = Math.max(group.right, c);
    });
  });
  const {axis, start, removed} = change;
  groups.forEach(({master, cells, ...area}) => {
    if (!master) return;
    const place = axis === 'row' ? master.row : master.col;
    const isGone = isOwn && place >= start && place < start + removed;
    const {formula} = master._val.model;
    const base = {row: master.row, column: master.col};
    const parsed = parse(formula);
    if (!isGone && isSameForAll(parsed, change, {areas: [area], base, sheet, isOwn})) {
      const refs = change.removed ? parsed.refs.filter(ref => pointsTo(ref, sheet, isOwn)) : [];
      cells.forEach(cell => {
        const by = axis === 'row' ? cell.row - master.row : cell.col - master.col;
        if (refs.some(ref => losesCells(ref, change, by))) cell._val.model.result = undefined;
      });
      return;
    }
    const {address} = master;
    cells.forEach(cell => {
      const {model} = cell._val;
      if (!model.formula) model.formula = slideFormula(formula, address, cell.address);
      model.sharedFormula = model.shareType = model.ref = undefined;
      cell._val._translatedFormula = undefined;
    });
  });
};

// Gives {parsed, result} if it is another one
const spliceFormula = (value, parsed, change, sheet, isOwn) => {
  let isOtherResult = false;
  const next = spliceCellFormula(parsed, change, sheet, isOwn, () => {
    isOtherResult = true;
  });
  // some of the cells of A:A can go away and the formula is the same
  if (next === parsed && !(isOtherResult && value.result !== undefined)) return undefined;
  return {parsed: next, result: isOtherResult ? undefined : value.result};
};

const spliceInput = (value, change) => {
  const ref = parse(value).refs[0];
  if (!ref) return value;
  const next = ref.splice(change);
  return next && next.text;
};

const moveInSheet = (worksheet, change, sheet, isOwn, skip, {PlainFormula, MovedFormula}) => {
  const move = plain => {
    // read once, however many rows come
    if (!plain.parsed) plain.parsed = parse(plain.formula);
    const next = spliceFormula(plain, plain.parsed, change, sheet, isOwn);
    return next ? new MovedFormula(next.parsed, next.result) : plain;
  };
  eachRow(worksheet, row => {
    if (skip.axis === 'row' && row.number >= skip.from && row.number < skip.to) return;
    const slots = row._slots;
    for (let i = 0; i < slots.length; i++) {
      const slot = slots[i];
      if (typeof slot !== 'object' || slot === null) continue;
      if (skip.axis === 'column' && i + 1 >= skip.from && i + 1 < skip.to) continue;
      if (slot instanceof PlainFormula) {
        slots[i] = move(slot);
      } else if (slot._raw instanceof PlainFormula) {
        slot._raw = move(slot._raw);
      } else if (slot._val !== undefined && isFormula(slot)) {
        const {model} = slot._val;
        slot._val._translatedFormula = undefined;
        if (typeof model.formula === 'string') {
          const next = spliceFormula(model, parse(model.formula), change, sheet, isOwn);
          if (next) {
            model.formula = next.parsed.text;
            model.result = next.result;
          }
        }
        if (model.dataTable && isOwn) {
          const table = {...model.dataTable};
          ['r1', 'r2'].forEach((name, k) => {
            if (!table[name]) return;
            const next = spliceInput(table[name], change);
            if (next) table[name] = next;
            // the input cell is gone, and Excel wants to know it
            else table[`del${k + 1}`] = '1';
          });
          model.dataTable = table;
        }
      }
    }
  });
};

// Before the cells move. `whole` is the change with the rows that only get other values. Gives what to
// do after that
const moveFormulas = (worksheet, change, whole, Cell) => {
  const {workbook, name} = worksheet;
  const sheet = name.toLowerCase();
  workbook.worksheets.forEach(other => splitShared(other, change, sheet, other === worksheet));
  return () => {
    workbook.worksheets.forEach(other => {
      // the new formulas are right for where they are
      const isOwn = other === worksheet;
      const skip = isOwn ? {axis: whole.axis, from: whole.start, to: whole.start + whole.inserted} : {};
      moveInSheet(other, change, sheet, isOwn, skip, Cell);
    });
  };
};

// `tables` are the tables or columns that are gone, see table-references.js
const loseTables = (workbook, tables, {PlainFormula}) => {
  const drop = formula => dropTableReferences(formula, tables);
  workbook.worksheets.forEach(worksheet => {
    eachRow(worksheet, row => {
      const slots = row._slots;
      const change = plain => {
        const formula = drop(plain.formula);
        return formula === plain.formula ? plain : new PlainFormula(formula);
      };
      for (let i = 0; i < slots.length; i++) {
        const slot = slots[i];
        if (typeof slot !== 'object' || slot === null) continue;
        if (slot instanceof PlainFormula) {
          slots[i] = change(slot);
        } else if (slot._raw instanceof PlainFormula) {
          slot._raw = change(slot._raw);
        } else if (slot._val !== undefined && isFormula(slot)) {
          const {model} = slot._val;
          slot._val._translatedFormula = undefined;
          const formula = typeof model.formula === 'string' ? drop(model.formula) : model.formula;
          if (formula !== model.formula) {
            model.formula = formula;
            model.result = undefined;
          }
        }
      }
    });
    worksheet.getTables().forEach(({table}) => {
      if (!table || !table.columns) return;
      table.columns.forEach((column, j) => {
        ['calculatedColumnFormula', 'totalsRowFormula'].forEach(key => {
          const formula = typeof column[key] === 'string' ? drop(column[key]) : column[key];
          if (formula !== column[key]) table.columns[j] = {...table.columns[j], [key]: formula};
        });
      });
    });
  });
  workbook.definedNames.changeFormulas(drop);
};

module.exports = {moveFormulas, loseTables};
