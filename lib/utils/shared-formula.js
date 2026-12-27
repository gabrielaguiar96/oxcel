const colCache = require('./col-cache');

const MAX_COLUMN = 16384;
const MAX_ROW = 1048576;

// Texts, names in quotes, names in [], whole columns or rows (A:B, 1:2), and words (with the sign
// that says that it is not a cell). Each character is read once, so a formula made to be slow takes
// no time
const LINE = '(\\$?)([a-z]{1,3}|[1-9]\\d{0,6})';
const WORD = '[\\w$.\\\\?\\u0080-\\uffff]';
const partRx = new RegExp(`"[^"]*"|'[^']*'|\\[[^[\\]]*]|${LINE}:${LINE}(?!${WORD}|[!(])|${WORD}+[!(]?`, 'gi');
const CRrx = /^([$])?([a-z]+)([$])?([1-9][0-9]*)$/i;

// What of a formula can move, with the texts between: a text, or {part, dollar1, line1, dollar2, line2}
// for A:B and 1:2, or {part, colDollar, col, rowDollar, row} for a cell
function piecesOf(formula) {
  const pieces = [];
  let done = 0;
  const add = (piece, at) => {
    if (at > done) pieces.push(formula.slice(done, at));
    pieces.push(piece);
    done = at + piece.part.length;
  };
  formula.replace(partRx, (part, dollar1, line1, dollar2, line2, at) => {
    if (line1) {
      const isRows = line1 <= MAX_ROW && line2 <= MAX_ROW;
      const isColumns = [line1, line2].every(line => /^[a-z]/i.test(line) && (line.length < 3 || line.toUpperCase() <= 'XFD'));
      // what is none of them stays
      if (!isRows && !isColumns) return;
      const [first, last] = [line1, line2].map(line => (isRows ? +line : colCache.l2n(line.toUpperCase())));
      add({part, isRows, dollar1, line1: first, dollar2, line2: last}, at);
      return;
    }
    const match = CRrx.exec(part);
    if (!match) return;
    const [, colDollar = '', letters, rowDollar = '', row] = match;
    const name = letters.toUpperCase();
    // > XFD is the highest col number in excel 2007 and beyond, so this is a named range
    if (name.length > 3 || (name.length === 3 && name > 'XFD')) return;
    add({part, colDollar, col: colCache.l2n(name), rowDollar, row: parseInt(row, 10)}, at);
  });
  if (done < formula.length) pieces.push(formula.slice(done));
  return pieces;
}

// The formula of these pieces as it is `down` rows below and `right` columns to the right. With `wrap` it
// goes on at the other side of the sheet, as Excel does for a rule of many cells, and not for a copy
function movePieces(pieces, down, right, wrap = false) {
  // a row or a column, or undefined out of the sheet
  const place = (line, max) => {
    if (wrap) return ((((line - 1) % max) + max) % max) + 1;
    return line < 1 || line > max ? undefined : line;
  };

  let formula = '';
  for (let i = 0; i < pieces.length; i++) {
    const piece = pieces[i];
    if (typeof piece === 'string') {
      formula += piece;
    } else if (piece.line1 !== undefined) {
      const {isRows, dollar1, line1, dollar2, line2} = piece;
      const by = isRows ? down : right;
      const max = isRows ? MAX_ROW : MAX_COLUMN;
      const first = place(line1 + (dollar1 ? 0 : by), max);
      const last = place(line2 + (dollar2 ? 0 : by), max);
      if (first === undefined || last === undefined) formula += '#REF!';
      else if (isRows) formula += `${dollar1}${first}:${dollar2}${last}`;
      else formula += `${dollar1}${colCache.n2l(first)}:${dollar2}${colCache.n2l(last)}`;
    } else if (wrap && piece.row > MAX_ROW) {
      // no sheet has this row, so it is a name too
      formula += piece.part;
    } else {
      const {colDollar, rowDollar} = piece;
      const col = place(colDollar ? piece.col : piece.col + right, MAX_COLUMN);
      const row = place(rowDollar ? piece.row : piece.row + down, MAX_ROW);
      // out of the sheet, as when one copies the cell in Excel
      if (col === undefined || row === undefined) formula += '#REF!';
      else formula += colDollar + colCache.n2l(col) + rowDollar + row;
    }
  }
  return formula;
}

// Many cells have the same formula, and a row may have one for each of its columns
const MOST = 64;
const LONG = 1000;
let known = new Map();
let last = {};

// A text of an engine is a piece of a long one, and would keep all of it here
const ownCopy = text => {
  const copy = Buffer.from(text).toString();
  // half of a character
  return copy === text ? copy : Buffer.from(text, 'utf16le').toString('utf16le');
};

function knownPieces(formula) {
  if (formula === last.formula) return last.pieces;
  let entry = known.get(formula);
  if (!entry) {
    const own = ownCopy(formula);
    entry = {formula: own, pieces: piecesOf(own)};
    // of the long ones, only the last stays in memory
    if (own.length <= LONG) {
      // not `clear`: in V8 what a Map had before points to what it has now, and in old memory it would keep all of it
      if (known.size >= MOST) known = new Map();
      known.set(own, entry);
    }
  }
  last = entry;
  return entry.pieces;
}

function moveFormula(formula, down, right, wrap) {
  return movePieces(knownPieces(formula), down, right, wrap);
}

function slideFormula(formula, fromCell, toCell) {
  const from = colCache.decode(fromCell);
  const to = colCache.decode(toCell);
  return moveFormula(formula, to.row - from.row, to.col - from.col);
}

module.exports = {
  partRx,
  MAX_ROW,
  MAX_COLUMN,
  piecesOf,
  movePieces,
  moveFormula,
  slideFormula,
};
