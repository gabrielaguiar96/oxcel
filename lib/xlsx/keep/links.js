// The links of a file that are not in `cell.value`, or not in all of it: of many cells at once, of a
// formula, and of a cell that is not in the file. The list is [{ref, hyperlink, tooltip}].
const Enums = require('../../doc/enums');
const lazy = require('../../utils/lazy')({
  colCache: () => require('../../utils/col-cache'),
  RangeIndex: () => require('../../utils/range-index'),
  Types: () => require('../../engine/types'),
  Hyperlinks: () => require('../hyperlinks'),
  Moves: () => require('./moves'),
});

const {ValueType} = Enums;
const CELL = /^[A-Z]{1,3}\d{1,7}$/;
const RANGE = /^[A-Z]{1,3}\d{1,7}:[A-Z]{1,3}\d{1,7}$/;
const REF = /^[A-Z]{1,3}\d{1,7}(?::[A-Z]{1,3}\d{1,7})?$/;

// calls back with the row, the column and if it is a formula, for each cell of a sheet that was read now
const eachCell = ({packed, rows}, callback) => {
  if (!packed) {
    (rows || []).forEach(row =>
      row.cells.forEach(({address, type}) => {
        if (!address) return;
        const place = lazy.colCache.decodeAddress(address);
        callback(place.row, place.col, type === ValueType.Formula);
      })
    );
    return;
  }
  const {rows: numbers, ends, cols, types, values, xml} = packed;
  let i = 0;
  numbers.forEach((row, k) => {
    for (; i < ends[k]; i++) {
      const isFormula =
        types[i] === lazy.Types.XML
          ? /<(?:\w+:)?f[\s>/]/.test(xml[values[i]])
          : types[i] >= lazy.Types.FORMULA;
      callback(row, cols[i], isFormula);
    }
  });
};

const keyOf = (row, col) => (row * 16384) + col;

const LETTER = 64;
const DIGIT = 48;

// True if each link is for one cell that is in the file and is no formula, and they are in the order of the cells:
// almost always, and then the cells have them all
const isUsual = ({packed, hyperlinks}) => {
  if (!packed) return false;
  const {rows, ends, cols, types} = packed;
  let k = 0;
  let i = 0;
  for (const {address = '', rId, target} of hyperlinks) {
    // one that is only a tip
    if (!rId && !target) return false;
    let row = 0;
    let col = 0;
    for (let at = 0; at < address.length; at++) {
      const c = address.charCodeAt(at);
      if (c > LETTER && c <= LETTER + 26 && !row) col = (col * 26) + (c - LETTER);
      else if (c >= DIGIT && c < DIGIT + 10 && col) row = (row * 10) + (c - DIGIT);
      else return false;
    }
    while (k < rows.length && rows[k] < row) k++;
    if (!row || rows[k] !== row) return false;
    if (k && i < ends[k - 1]) i = ends[k - 1];
    while (i < ends[k] && cols[i] < col) i++;
    if (i === ends[k] || cols[i] !== col || types[i] === lazy.Types.XML || types[i] >= lazy.Types.FORMULA) {
      return false;
    }
  }
  return true;
};

const readLinks = (worksheet, rels) => {
  if (!(worksheet.hyperlinks || []).length || isUsual(worksheet)) return undefined;
  const links = [];
  const single = new Map();
  // the first one with that number, as anywhere else
  const byId = new Map(rels.map(rel => [rel.Id, rel]).reverse());
  const relOf = ({rId}) => rId && byId.get(rId);
  const add = link => {
    const {address, target, tooltip} = link;
    const rel = relOf(link);
    const hyperlink = lazy.Hyperlinks.hyperlinkOf(rel ? rel.Target : undefined, target);
    if (hyperlink) links.push({ref: address, hyperlink, ...(tooltip && {tooltip})});
  };
  worksheet.hyperlinks.forEach(link => {
    const {address, rId, target, tooltip} = link;
    if (!rId && !target) {
      // it goes nowhere and only shows a tip. No cell has it
      if (tooltip && REF.test(address)) links.push({ref: address, tooltip});
    } else if (CELL.test(address)) {
      const {row, col} = lazy.colCache.decodeAddress(address);
      single.set(keyOf(row, col), link);
    } else if (RANGE.test(address)) add(link);
  });
  if (single.size) {
    eachCell(worksheet, (row, col, isFormula) => {
      const key = keyOf(row, col);
      const found = single.get(key);
      // the model has the link of any other cell. See CellXform.reconcile
      if (found && !(isFormula && !relOf(found))) single.delete(key);
    });
    single.forEach(add);
  }
  return links.length ? links : undefined;
};

// Puts the links of a file in `hyperlinks`, the list of {address, target, tooltip} that the cells gave.
// One of many cells is whole again if no cell in it has another value than a formula without the link
const followLinks = (links, worksheet, moves, hyperlinks) => {
  const index = new lazy.RangeIndex();
  const ranges = [];
  const tips = [];
  links.forEach(({ref, hyperlink, tooltip}) => {
    const now = lazy.Moves.moveReference(ref, moves);
    if (!now) return;
    if (!hyperlink) {
      tips.push({address: now, tooltip});
      return;
    }
    const {top, left, bottom, right, row, col} = lazy.colCache.decode(now);
    const range = {top: top || row, left: left || col, bottom: bottom || row, right: right || col};
    Object.assign(range, {ref: now, hyperlink, tooltip, isWhole: true, formulas: []});
    ranges.push(range);
    index.add(range);
  });
  const isOf = (range, {target, tooltip}) => range.hyperlink === target && (range.tooltip || '') === (tooltip || '');

  worksheet._rows.forEach((row, i) => {
    if (!row || !index.find({top: i + 1, left: 1, bottom: i + 1, right: 16384})) return;
    for (let c = 1; c <= row.cellCount; c++) {
      const cell = row.findCell(c);
      const range = cell && index.findAt(i + 1, c);
      if (!range) continue;
      const {type} = cell;
      if (type === ValueType.Null || type === ValueType.Merge) continue;
      if (type === ValueType.Formula) range.formulas.push(cell.address);
      else if (type !== ValueType.Hyperlink || !isOf(range, {target: cell.hyperlink, tooltip: cell.value.tooltip})) {
        range.isWhole = false;
      }
    }
  });

  const left = hyperlinks.filter(link => {
    const {row, col} = lazy.colCache.decodeAddress(link.address);
    const range = index.findAt(row, col);
    return !range || !range.isWhole || !isOf(range, link);
  });
  const add = (address, {hyperlink: target, tooltip}) => left.push({address, target, tooltip});
  ranges.forEach(range => {
    if (range.isWhole) add(range.ref, range);
    else range.formulas.forEach(address => add(address, range));
  });
  const used = new Set(left.map(({address}) => address));
  return left.concat(tips.filter(({address}) => !used.has(address)));
};

module.exports = {readLinks, followLinks};
