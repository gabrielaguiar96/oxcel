'use strict';

// With `workbook.moveFormulas`: the formulas in the cells of all the sheets still mean the same cells
// after the rows or columns of one came or went
const {parse} = require('../utils/references');
const {spliceCellFormula, isSameForAll, getsOtherCells, pointsTo} = require('../utils/splice-references');
const {slideFormula} = require('../utils/shared-formula');
const {hasName} = require('../utils/table-references');
const Enums = require('./enums');

const isAbout = (parsed, names) => names.size > 0 && parsed.texts.some(text => hasName(text, names));

const isFormula = cell => cell._val !== undefined && cell._val.type === Enums.ValueType.Formula;

const eachRow = (worksheet, callback) => worksheet._rows.forEach(row => row && callback(row));

// A shared formula is one text for many cells. If the change is not the same for all of them, each gets
// a formula of its own. This comes before the cells move
const splitShared = (worksheet, change, sheet, isOwn, names) => {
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
      const refs = parsed.refs.filter(ref => pointsTo(ref, sheet, isOwn, parsed));
      const isOther = isAbout(parsed, names);
      cells.forEach(cell => {
        const by = axis === 'row' ? cell.row - master.row : cell.col - master.col;
        if (isOther || refs.some(ref => getsOtherCells(ref, change, by))) cell._val.result = undefined;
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

// Gives {parsed, isOtherResult} if it is another one, or looks at other cells
const spliceFormula = (parsed, change, sheet, isOwn, names) => {
  let isOtherResult = isAbout(parsed, names);
  const next = spliceCellFormula(parsed, change, sheet, isOwn, () => {
    isOtherResult = true;
  });
  // some of the cells of A:A can go away, or of a name, and the formula is the same
  if (next === parsed && !isOtherResult) return undefined;
  return {parsed: next, isOtherResult};
};

const spliceInput = (value, change) => {
  const ref = parse(value).refs[0];
  if (!ref) return value;
  const next = ref.splice(change);
  return next && next.text;
};

const moveInSheet = (worksheet, change, sheet, isOwn, names, skip, {PlainFormula, MovedFormula}) => {
  const {workbook} = worksheet;
  const move = plain => {
    workbook._hasOldResults = true;
    // read once, however many rows come
    if (!plain.parsed) plain.parsed = parse(plain.formula);
    const next = spliceFormula(plain.parsed, change, sheet, isOwn, names);
    return next ? new MovedFormula(next.parsed, next.isOtherResult ? undefined : plain.result) : plain;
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
        workbook._hasOldResults = true;
        slot._val._translatedFormula = undefined;
        if (typeof model.formula === 'string') {
          const next = spliceFormula(parse(model.formula), change, sheet, isOwn, names);
          if (next) {
            model.formula = next.parsed.text;
            if (next.isOtherResult) slot._val.result = undefined;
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

// Before the cells move. `whole` is the change with the rows that only get other values, and `tables` those of tablesOfCut. Gives what to
// do after that
const moveFormulas = (worksheet, change, whole, Cell, tables) => {
  const {workbook} = worksheet;
  const sheet = workbook._keyOfSheet(worksheet);
  // those that have other cells now: the results of their formulas are old
  const names = new Set([...workbook.definedNames.namesOfCut(worksheet.name, change), ...tables]);
  workbook.worksheets.forEach(other => splitShared(other, change, sheet, other === worksheet, names));
  return () => {
    workbook.worksheets.forEach(other => {
      // the new formulas are right for where they are
      const isOwn = other === worksheet;
      const skip = isOwn ? {axis: whole.axis, from: whole.start, to: whole.start + whole.inserted} : {};
      moveInSheet(other, change, sheet, isOwn, names, skip, Cell);
    });
  };
};

// `look(formula)` gives {text, isLost} for the formulas in all the cells. With `isLost` the old result is wrong
const changeFormulas = (workbook, look, {PlainFormula}) => {
  workbook.worksheets.forEach(worksheet => {
    // the first cells of shared formulas, and the others, that have no text
    const lost = new Set();
    const copies = [];
    const change = plain => {
      const {text, isLost} = look(plain.formula);
      if (text === plain.formula) return plain;
      return isLost ? new PlainFormula(text) : new PlainFormula(text, plain.result);
    };
    eachRow(worksheet, row => {
      const slots = row._slots;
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
          if (typeof model.formula !== 'string') {
            if (model.sharedFormula) copies.push(slot._val);
            continue;
          }
          const {text, isLost} = look(model.formula);
          if (text === model.formula) continue;
          model.formula = text;
          if (!isLost) continue;
          slot._val.result = undefined;
          if (model.shareType === 'shared') lost.add(slot.address);
        }
      }
    });
    copies.forEach(value => {
      if (lost.has(value.model.sharedFormula)) value.result = undefined;
    });
  });
};

// `drop(formula)` gives the formula without the tables and columns that are gone
const loseTables = (workbook, drop, Cell) => {
  changeFormulas(workbook, formula => ({text: drop(formula), isLost: true}), Cell);
  workbook.definedNames.changeFormulas(drop);
};

module.exports = {moveFormulas, changeFormulas, loseTables};
