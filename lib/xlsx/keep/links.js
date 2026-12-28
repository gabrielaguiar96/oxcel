// The links of a file that are not in `cell.value`, or not in all of it: of many cells at once, of a
// formula, and of a cell that is not in the file. The list is [{ref, hyperlink, tooltip, masters}]. `masters` are
// the links that merged cells in this one had of their own, in the same form.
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

// True if the cells have all the links, as almost always. `again` gets the places in the list of the ones for the
// same cell as the one before
const isUsual = ({packed, hyperlinks}, again) => {
  if (!packed) return false;
  const cells = new Cells(packed);
  let last = -1;
  return hyperlinks.every((link, n) => {
    // one that is only a tip
    if (!link.rId && !link.target) return false;
    if (!cells.has(link)) return false;
    if (cells.i === last) again.push(n);
    last = cells.i;
    return true;
  });
};

const placeOf = ({top, left, bottom, right, row, col}) => ({
  top: top || row,
  left: left || col,
  bottom: bottom || row,
  right: right || col,
});

// The key of the cell that is in `address` from `start` to `end`, with no other object: a sheet can have many links
const keyIn = (address, start, end) => {
  let i = start;
  let col = 0;
  let row = 0;
  for (; i < end && address.charCodeAt(i) > LETTER; i++) col = (col * 26) + address.charCodeAt(i) - LETTER;
  for (; i < end; i++) row = (row * 10) + address.charCodeAt(i) - DIGIT;
  return keyOf(row, col);
};

const colOf = key => ((key - 1) % 16384) + 1;

const rowOf = key => (key - colOf(key)) / 16384;

// The first row of each link of many cells, or undefined if they are in another order
const topsOf = links => {
  const tops = [];
  let before = 0;
  for (const {address} of links) {
    const colon = address.indexOf(':');
    const top = rowOf(Math.min(keyIn(address, 0, colon), keyIn(address, colon + 1, address.length)));
    if (top < before) return undefined;
    before = top;
    tops.push(top);
  }
  return tops;
};

// The keys of the first cells of merged ones that have a link of their own, or undefined
const mastersOf = ({mergeCells}, single) => {
  const keys = (mergeCells || []).map(ref => keyIn(ref, 0, ref.indexOf(':'))).filter(key => single.has(key));
  return keys.length ? new Set(keys) : undefined;
};

// More links than this under others are not counted: it takes time, and nobody goes through so many
const MOST = 100;

// `overlap` gets how many links are not in all of their cells, because another one is there, and if there can be more
const readLinks = (worksheet, rels, overlap) => {
  const {hyperlinks} = worksheet;
  // the first one with that number, as anywhere else. It looks only at as many of them as it needs
  const byId = new Map();
  let known = 0;
  const relOf = ({rId}) => {
    if (!rId) return undefined;
    let rel = byId.get(rId);
    for (; !rel && known < rels.length; known++) {
      const one = rels[known];
      if (!byId.has(one.Id)) byId.set(one.Id, one);
      if (one.Id === rId) rel = one;
    }
    return rel;
  };
  const hyperlinkOf = link => {
    const rel = relOf(link);
    return lazy.Hyperlinks.hyperlinkOf(rel ? rel.Target : undefined, link.target);
  };
  const lost = new Set();
  const isSame = (one, other) => hyperlinkOf(one) === hyperlinkOf(other) && (one.tooltip || '') === (other.tooltip || '');
  // the one that a cell has of two, and the other one is lost
  const oneOf = (before, link) => {
    // one that goes nowhere takes no place
    if (!hyperlinkOf(link)) return before;
    if (!isSame(before, link) && hyperlinkOf(before)) lost.add(before);
    return link;
  };

  const again = [];
  if (isUsual(worksheet, again)) {
    let before;
    for (let i = 0; i < again.length && lost.size < MOST; i++) {
      const n = again[i];
      if (again[i - 1] !== n - 1) before = hyperlinks[n - 1];
      before = oneOf(before, hyperlinks[n]);
    }
    if (lost.size) overlap(lost.size, lost.size === MOST);
    return undefined;
  }

  const links = [];
  const single = new Map();
  const add = link => {
    const {address, tooltip} = link;
    const hyperlink = hyperlinkOf(link);
    const found = hyperlink && {ref: address, hyperlink, ...(tooltip && {tooltip})};
    if (found) links.push(found);
    return found;
  };
  const many = [];
  // the same ones in `links`
  const added = [];
  // if each link starts after the end of all before it, by rows and then by columns: no two have a cell in common then
  let areApart = true;
  let end = 0;
  hyperlinks.forEach(link => {
    const {address, tooltip} = link;
    if (!link.rId && !link.target) {
      // it goes nowhere and only shows a tip. No cell has it
      if (tooltip && REF.test(address)) links.push({ref: address, tooltip});
    } else if (CELL.test(address)) {
      const key = keyIn(address, 0, address.length);
      if (key <= end) areApart = false;
      end = key;
      const before = single.get(key);
      // after many of them, no look at the rels: that is what takes the time
      if (before && lost.size === MOST) single.set(key, link);
      else single.set(key, before ? oneOf(before, link) : link);
    } else if (RANGE.test(address)) {
      many.push(link);
      if (areApart) {
        const colon = address.indexOf(':');
        const first = keyIn(address, 0, colon);
        const last = keyIn(address, colon + 1, address.length);
        const cols = colOf(last) - colOf(first);
        // the corners can be in another order
        areApart = first > end && last >= first && cols >= 0;
        // the next one can be at the side of one with many rows
        end = last - first === cols ? last : last - colOf(last) + 16384;
      }
      added.push(add(link));
    }
  });
  if (single.size) {
    const masters = many.length && !areApart && mastersOf(worksheet, single);
    const ranges = many.length && !areApart && (lost.size < MOST || masters) && new lazy.RangeIndex();
    const tops = ranges && topsOf(many);
    let next = 0;
    eachCell(worksheet, (row, col, isFormula) => {
      const key = keyOf(row, col);
      const found = single.get(key);
      // the model has the link of any other cell. See CellXform.reconcile
      if (!found || (isFormula && !relOf(found))) return;
      single.delete(key);
      // the cell has only one of the two. See `linkOf` in ../hyperlinks.js
      const isMaster = masters && masters.has(key);
      if (!ranges || (lost.size === MOST && !isMaster) || !hyperlinkOf(found)) return;
      // most files have them in the order of the cells, and need only the first ones if many cells have two links
      for (; next < many.length && (!tops || tops[next] <= row); next++) {
        const link = many[next];
        ranges.add({...placeOf(lazy.colCache.decode(link.address)), link, own: added[next]});
      }
      const range = ranges.findAt(row, col);
      if (!range || isSame(range.link, found)) return;
      if (lost.size < MOST) lost.add(relOf(found) ? range.link : found);
      if (isMaster && range.own) {
        range.own.masters = range.own.masters || [];
        range.own.masters.push({ref: found.address, hyperlink: hyperlinkOf(found), tooltip: found.tooltip});
      }
    });
    single.forEach(add);
  }
  if (lost.size) overlap(lost.size, lost.size === MOST);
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
  const tips = [];
  links.forEach(({ref, hyperlink, tooltip, masters = []}) => {
    const now = lazy.Moves.moveReference(ref, moves);
    if (!now) return;
    if (!hyperlink) {
      tips.push({address: now, tooltip});
      return;
    }
    const range = placeOf(lazy.colCache.decode(now));
    const own = new Map(masters.map(one => [lazy.Moves.moveReference(one.ref, moves), one]));
    Object.assign(range, {ref: now, hyperlink, tooltip, holes: [], own});
    ranges.push(range);
    index.add(range);
  });
  const isOf = (range, {target, tooltip}) => range.hyperlink === target && (range.tooltip || '') === (tooltip || '');
  const linkOf = cell => ({target: cell.hyperlink, tooltip: cell.value.tooltip});
  const isHole = (range, cell) => {
    const {type} = cell;
    if (type === ValueType.Null || type === ValueType.Formula) return false;
    // it has no value of its own, so it goes with the first cell, if that one has not the link of the file any more
    if (type === ValueType.Merge) {
      const {master} = cell;
      if (index.findAt(master.row, master.col) !== range || !isHole(range, master)) return false;
      const own = range.own.get(master.address);
      return !own || master.type !== ValueType.Hyperlink || !isOf(own, linkOf(master));
    }
    return type !== ValueType.Hyperlink || !isOf(range, linkOf(cell));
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
  if (!tips.length) return left;
  const used = new Set(left.map(({address}) => address));
  return left.concat(tips.filter(({address}) => !used.has(address)));
};

module.exports = {readLinks, followLinks};
