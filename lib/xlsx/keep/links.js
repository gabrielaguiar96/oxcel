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

// Goes over the cells of a sheet that was read now, for links that are in the order of the cells.
// The methods are small for V8: see ../../utils/fast-sax.js
class Cells {
  constructor({rows, ends, cols, types}) {
    this.rows = rows;
    this.ends = ends;
    this.cols = cols;
    this.types = types;
    this.k = 0;
    this.i = 0;
    this.row = 0;
    this.col = 0;
  }

  // false for all that is not an address like B12
  decode(address) {
    let row = 0;
    let col = 0;
    for (let at = 0; at < address.length; at++) {
      const c = address.charCodeAt(at);
      if (c > LETTER && c <= LETTER + 26 && !row) col = (col * 26) + (c - LETTER);
      else if (c >= DIGIT && c < DIGIT + 10 && col) row = (row * 10) + (c - DIGIT);
      else return false;
    }
    this.row = row;
    this.col = col;
    return row > 0;
  }

  // true if the link is for one cell that is in the file and is no formula, and not before the one of the last call
  has({address = ''}) {
    if (!this.decode(address)) return false;
    const {rows, ends, cols, types, row, col} = this;
    let {k, i} = this;
    while (k < rows.length && rows[k] < row) k++;
    if (rows[k] !== row) return false;
    if (k && i < ends[k - 1]) i = ends[k - 1];
    while (i < ends[k] && cols[i] < col) i++;
    this.k = k;
    this.i = i;
    return i < ends[k] && cols[i] === col && types[i] !== lazy.Types.XML && types[i] < lazy.Types.FORMULA;
  }
}

// True if the cells have all the links, as almost always
const isUsual = ({packed, hyperlinks}) => {
  if (!packed) return false;
  const cells = new Cells(packed);
  return hyperlinks.every(link => cells.has(link));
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
    const {address} = link;
    if (CELL.test(address)) {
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

// The refs of a range without some of its cells, that are in order. Rows that lose the same columns stay together
const refsWithout = ({top, left, bottom, right}, holes) => {
  const refs = [];
  const add = (span, first, last) => {
    const start = lazy.colCache.n2l(span.left) + first;
    const end = lazy.colCache.n2l(span.right) + last;
    refs.push(start === end ? start : `${start}:${end}`);
  };
  // the columns that are left in the rows from `since` on
  let spans = [];
  let since = top;
  const isSame = (span, i) => span.left === spans[i].left && span.right === spans[i].right;
  const change = (row, next) => {
    if (next.length === spans.length && next.every(isSame)) return;
    if (row > since) spans.forEach(span => add(span, since, row - 1));
    spans = next;
    since = row;
  };
  const all = [{left, right}];
  let row = top;
  for (let i = 0; i < holes.length; ) {
    const hole = holes[i].row;
    if (hole > row) change(row, all);
    const next = [];
    let from = left;
    for (; i < holes.length && holes[i].row === hole; i++) {
      const {col} = holes[i];
      if (col > from) next.push({left: from, right: col - 1});
      from = col + 1;
    }
    if (from <= right) next.push({left: from, right});
    change(hole, next);
    row = hole + 1;
  }
  if (row <= bottom) change(row, all);
  change(bottom + 1, []);
  return refs;
};

// Puts the links of a file in `hyperlinks`, the list of {address, target, tooltip} that the cells gave.
// One of many cells is for all of them again, but for the cells that have another value than a formula now
const followLinks = (links, worksheet, moves, hyperlinks) => {
  const index = new lazy.RangeIndex();
  const ranges = [];
  links.forEach(({ref, hyperlink, tooltip}) => {
    const now = lazy.Moves.moveReference(ref, moves);
    if (!now) return;
    const {top, left, bottom, right, row, col} = lazy.colCache.decode(now);
    const range = {top: top || row, left: left || col, bottom: bottom || row, right: right || col};
    Object.assign(range, {ref: now, hyperlink, tooltip, holes: []});
    ranges.push(range);
    index.add(range);
  });
  const isOf = (range, {target, tooltip}) => range.hyperlink === target && (range.tooltip || '') === (tooltip || '');
  const isHole = (range, cell) => {
    const {type} = cell;
    if (type === ValueType.Null || type === ValueType.Formula) return false;
    // it has no value of its own, so it goes with the first cell
    if (type === ValueType.Merge) {
      const {master} = cell;
      return index.findAt(master.row, master.col) === range && isHole(range, master);
    }
    return type !== ValueType.Hyperlink || !isOf(range, {target: cell.hyperlink, tooltip: cell.value.tooltip});
  };

  worksheet._rows.forEach((row, i) => {
    if (!row || !index.find({top: i + 1, left: 1, bottom: i + 1, right: 16384})) return;
    for (let c = 1; c <= row.cellCount; c++) {
      const cell = row.findCell(c);
      const range = cell && index.findAt(i + 1, c);
      if (range && isHole(range, cell)) range.holes.push({row: i + 1, col: c});
    }
  });

  const left = hyperlinks.filter(link => {
    const {row, col} = lazy.colCache.decodeAddress(link.address);
    const range = index.findAt(row, col);
    return !range || !isOf(range, link);
  });
  ranges.forEach(range => {
    const {ref, hyperlink: target, tooltip, holes} = range;
    const refs = holes.length ? refsWithout(range, holes) : [ref];
    refs.forEach(address => left.push({address, target, tooltip}));
  });
  return left;
};

module.exports = {readLinks, followLinks};
