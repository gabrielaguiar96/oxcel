/* eslint-disable max-classes-per-file */
// The cells, ranges, columns and rows in a formula, and where they are after rows or columns came or
// went. A formula is read once, in linear time, so one made to be slow takes no time.
const colCache = require('./col-cache');
const {namesIn} = require('./table-references');
const {partRx, MAX_ROW, MAX_COLUMN} = require('./shared-formula');

const LOST = '#REF!';
const MAX = {row: MAX_ROW, column: MAX_COLUMN};

const CELL = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})$/i;
const RANGE_END = /:(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})(?![\w$.\\(!\u0080-\uffff])/iy;

const toColumn = letters => (letters.length < 3 || letters.toUpperCase() <= 'XFD' ? colCache.l2n(letters.toUpperCase()) : undefined);

// The first and the last row or column after a change, or undefined if nothing is left. A range gets
// bigger if something comes in the middle. `change` is {axis, start, removed, inserted}
const spliceSpan = (first, last, {axis, start, removed, inserted}) => {
  // whole columns or rows stay whole
  if (first === 1 && last === MAX[axis]) return [first, last];
  const end = start + removed;
  const move = inserted - removed;
  const from = first < start ? first : Math.max(first, end) + move;
  const to = last >= end ? last + move : Math.min(last, start - 1);
  return from > to || from > MAX[axis] ? undefined : [from, Math.min(to, MAX[axis])];
};

// One of: a cell (`isRange` is false), a range, whole columns (without rows) or whole rows (without
// columns). `$` has the signs of the two ends: [column, row, column, row]. `sheet` is the name before
// it in small letters, undefined if there is none, or null for what is not one sheet of this workbook
class Reference {
  constructor(sheet, $, col, row, endCol, endRow, isRange) {
    this.sheet = sheet;
    this.$ = $;
    this.col = col;
    this.row = row;
    this.endCol = endCol;
    this.endRow = endRow;
    this.isRange = isRange;
  }

  get text() {
    const [col$, row$, endCol$, endRow$] = this.$;
    const place = (sign, col, signRow, row) =>
      (col === undefined ? '' : sign + colCache.n2l(col)) + (row === undefined ? '' : signRow + row);
    const start = place(col$, this.col, row$, this.row);
    return this.isRange ? `${start}:${place(endCol$, this.endCol, endRow$, this.endRow)}` : start;
  }

  // true if it is another place in the formula of another cell
  get isRelative() {
    const {col, row, $: [a, b, c, d]} = this;
    return (!!col && !(a && c)) || (!!row && !(b && d));
  }

  // The two ends for an axis, and if they have a $
  ends(axis) {
    const [col$, row$, endCol$, endRow$] = this.$;
    return axis === 'row' ? [this.row, this.endRow, !!row$, !!endRow$] : [this.col, this.endCol, !!col$, !!endCol$];
  }

  withEnds(axis, first, last) {
    const {sheet, $, col, row, endCol, endRow} = this;
    // a cell can become a range: the copies of its row
    const isRange = this.isRange || first !== last;
    return axis === 'row'
      ? new Reference(sheet, $, col, first, endCol, last, isRange)
      : new Reference(sheet, $, first, row, last, endRow, isRange);
  }

  // after a change of the sheet that it points to. Undefined if it is lost
  splice(change) {
    const {axis} = change;
    const [a, b] = this.ends(axis);
    if (a === undefined || (a < change.start && b < change.start)) return this;
    const span = a <= b ? spliceSpan(a, b, change) : spliceSpan(b, a, change);
    if (!span) return undefined;
    const [first, last] = a <= b ? span : span.reverse();
    return first === a && last === b ? this : this.withEnds(axis, first, last);
  }
}

// `texts` has one more than `refs`: the formula is texts[0], refs[0], texts[1], refs[1]...
class Formula {
  constructor(texts, refs) {
    this.texts = texts;
    this.refs = refs;
    this._names = undefined;
  }

  get text() {
    let text = this.texts[0];
    for (let i = 0; i < this.refs.length; i++) text += this.refs[i].text + this.texts[i + 1];
    return text;
  }

  // true if it is another formula in another cell
  get isRelative() {
    return this.refs.some(ref => ref.isRelative);
  }

  // the names of cells and tables in it, in small letters. They are the same wherever its references are
  get names() {
    if (!this._names) this._names = namesIn(this.texts.join('#'));
    return this._names;
  }

  // `change(ref)` gives the new reference, the same one, or undefined if it is lost
  map(change) {
    let texts;
    let refs;
    for (let i = 0; i < this.refs.length; i++) {
      const ref = this.refs[i];
      const next = change(ref);
      if (next !== ref && !refs) {
        refs = this.refs.slice(0, i);
        texts = this.texts.slice(0, i + 1);
      }
      if (refs) {
        if (next) {
          refs.push(next);
          texts.push(this.texts[i + 1]);
        } else {
          texts[texts.length - 1] += LOST + this.texts[i + 1];
        }
      }
    }
    if (!refs) return this;
    const next = new Formula(texts, refs);
    next._names = this._names;
    return next;
  }

  // For a list, like 'A1:B2 C3': undefined if nothing is left, and what is lost takes its comma with it
  mapList(change) {
    const refs = this.refs.map(change);
    if (refs.every((ref, i) => ref === this.refs[i])) return this;
    const left = refs.map((ref, i) => ref && i).filter(i => i !== undefined);
    if (!left.length) return undefined;
    const texts = left.map((i, k) => this.texts[k ? i : 0]);
    return new Formula([...texts, this.texts[this.refs.length]], left.map(i => refs[i]));
  }
}

const parts = new RegExp(partRx.source, partRx.flags);

const parse = formula => {
  const texts = [];
  const refs = [];
  let from = 0; // of the text after the last reference
  let name; // of a sheet, if a ! comes next
  let nameEnd = -1;
  let nameStart = -1;
  let refEnd = -1;
  const add = (ref, start, end) => {
    texts.push(formula.slice(from, start));
    refs.push(ref);
    from = refEnd = parts.lastIndex = end;
  };

  parts.lastIndex = 0;
  for (let match = parts.exec(formula); match; match = parts.exec(formula)) {
    const [part, $1, line1, $2, line2] = match;
    const start = match.index;
    const end = start + part.length;
    const before = formula[start - 1];

    if (part[0] === '\'') {
      // 'it''s' comes in two parts: 'it' and 's'
      const isMore = nameEnd === start && name !== undefined;
      name = isMore ? `${name}'${part.slice(1, -1)}` : part.slice(1, -1);
      if (!isMore) nameStart = start;
      nameEnd = end;
    } else if (part.endsWith('!')) {
      // [1]Sheet!, #REF! and the last name in Jan:Dec! are not one sheet of this workbook
      const isOther = before === ']' || before === '#' || (before === ':' && refEnd !== start - 1);
      name = isOther ? undefined : part.slice(0, -1);
      nameStart = start;
      nameEnd = end - 1;
    } else {
      let sheet;
      if (before === '!') {
        const isQuoted = nameEnd === start - 1 && name !== undefined;
        sheet = isQuoted && formula[nameStart - 1] !== ']' ? name.toLowerCase() : null;
      }
      if (line1) {
        if (/\d/.test(line1)) {
          if (line1 <= MAX_ROW && line2 <= MAX_ROW) {
            add(new Reference(sheet, ['', $1, '', $2], undefined, +line1, undefined, +line2, true), start, end);
          }
        } else if (!/\d/.test(line2)) {
          const [first, last] = [toColumn(line1), toColumn(line2)];
          if (first && last) {
            add(new Reference(sheet, [$1, '', $2, ''], first, undefined, last, undefined, true), start, end);
          }
        }
      } else if (part.length <= 12) {
        const cell = CELL.exec(part);
        const col = cell && +cell[4] <= MAX_ROW && toColumn(cell[2]);
        // the end of a range that starts with something else, like a function, is a cell too
        if (col) {
          RANGE_END.lastIndex = end;
          const other = RANGE_END.exec(formula);
          const endCol = other && +other[4] <= MAX_ROW && toColumn(other[2]);
          if (endCol) {
            const $ = [cell[1], cell[3], other[1], other[3]];
            add(new Reference(sheet, $, col, +cell[4], endCol, +other[4], true), start, RANGE_END.lastIndex);
          } else {
            const $ = [cell[1], cell[3], cell[1], cell[3]];
            add(new Reference(sheet, $, col, +cell[4], col, +cell[4], false), start, end);
          }
        }
      }
    }
  }
  texts.push(formula.slice(from));
  return new Formula(texts, refs);
};

module.exports = {LOST, MAX, Reference, Formula, parse, spliceSpan};
