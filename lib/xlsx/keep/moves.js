// Where cells are after rows and columns came and went. A move is {axis, start, removed, inserted}:
// at `start`, `removed` rows or columns went away and then `inserted` new ones came. This is for
// what is kept from a file: Worksheet writes the lists, and they are used when the file is written. In
// `cellMoves` is all that happened to the cells, for what belongs to one: its link, its note. In `moves` is
// what happened to all the rest: nothing if only empty cells moved, or if a row only got other values.
const lazy = require('../../utils/lazy')({
  colCache: () => require('../../utils/col-cache'),
});

const MAX = {row: 1048576, column: 16384};

// The first and the last row or column of a range after a move, or undefined if all of it is gone.
// As in Excel, a range grows if something comes in the middle
const moveSpan = ([first, last], {axis, start, removed, inserted}) => {
  const end = start + removed;
  const by = inserted - removed;
  const from = first < start ? first : Math.max(first, end) + by;
  const to = last >= end ? last + by : Math.min(last, start - 1);
  return from > to || from > MAX[axis] ? undefined : [from, Math.min(to, MAX[axis])];
};

// Adds a move to a list. Many scripts insert rows one by one, and those make one move
const addMove = (moves = [], {axis, start, removed, inserted}) => {
  const move = {
    axis,
    start: Math.max(1, Math.floor(start) || 1),
    removed: Math.max(0, Math.floor(removed) || 0),
    inserted: Math.max(0, inserted),
  };
  if (!move.removed && !move.inserted) return moves;
  const last = moves[moves.length - 1];
  if (last && last.axis === axis) {
    const isInside = move.start >= last.start && move.start <= last.start + last.inserted;
    if (!move.removed && isInside) {
      last.inserted += move.inserted;
      return moves;
    }
    if (move.start === last.start && !last.inserted) {
      last.removed += move.removed;
      last.inserted = move.inserted;
      return moves;
    }
    // rows that get other values, one after the other
    const isReplaced = ({removed: gone, inserted: come}) => gone > 0 && gone === come;
    if (isReplaced(last) && isReplaced(move) && move.start === last.start + last.inserted) {
      last.removed += move.removed;
      last.inserted += move.inserted;
      return moves;
    }
  }
  moves.push(move);
  return moves;
};

const spanAfter = (span, moves, axis) => {
  let now = span;
  moves.forEach(move => {
    if (now && move.axis === axis) now = moveSpan(now, move);
  });
  return now;
};

// The same for the ends of a reference: whole columns and rows stay whole
const endsAfter = (span, moves, axis) => (span[0] === 1 && span[1] === MAX[axis] ? span : spanAfter(span, moves, axis));

const CELL = /^(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Z]{1,3})(\$?)(\d{1,7}))?$/i;
const LINES = /^(\$?)([A-Z]{1,3}|\d{1,7}):(\$?)([A-Z]{1,3}|\d{1,7})$/i;

const toColumn = letters => {
  let n = 0;
  for (const letter of letters.toUpperCase()) {
    n *= 26;
    n += letter.charCodeAt(0) - 64;
  }
  return n;
};
const sort = (a, b) => (a <= b ? [a, b] : [b, a]);

// A2, $A$2:$B$4, A:B or 1:3 after the moves, or undefined if it is gone
const moveReference = (text, moves) => {
  const cell = CELL.exec(text);
  if (cell) {
    const [, c1, left, r1, top, c2 = c1, right = left, r2 = r1, bottom = top] = cell;
    if (toColumn(left) > MAX.column || toColumn(right) > MAX.column || !+top || !+bottom) return text;
    const rows = endsAfter(sort(+top, +bottom), moves, 'row');
    const columns = endsAfter(sort(toColumn(left), toColumn(right)), moves, 'column');
    if (!rows || !columns) return undefined;
    const first = `${c1}${lazy.colCache.n2l(columns[0])}${r1}${rows[0]}`;
    return cell[6] === undefined ? first : `${first}:${c2}${lazy.colCache.n2l(columns[1])}${r2}${rows[1]}`;
  }
  const lines = LINES.exec(text);
  if (!lines) return text;
  const [, a, from, b, to] = lines;
  const isRow = /\d/.test(from);
  if (isRow !== /\d/.test(to)) return text;
  if (isRow) {
    const rows = endsAfter(sort(+from, +to), moves, 'row');
    return rows && `${a}${rows[0]}:${b}${rows[1]}`;
  }
  if (toColumn(from) > MAX.column || toColumn(to) > MAX.column) return text;
  const columns = endsAfter(sort(toColumn(from), toColumn(to)), moves, 'column');
  return columns && `${a}${lazy.colCache.n2l(columns[0])}:${b}${lazy.colCache.n2l(columns[1])}`;
};

// a list of ranges with spaces between them, or undefined if nothing is left
const moveRanges = (text, moves) => {
  if (!moves.length) return text;
  const list = text
    .split(/\s+/)
    .map(range => range && moveReference(range, moves))
    .filter(Boolean);
  return list.length ? list.join(' ') : undefined;
};

// Where a drawing is, for its first or its last row or column, counted from 0. If its row is gone, it
// goes to the one that took the place
const moveEdge = (index, moves, axis) => {
  let now = index + 1;
  moves.forEach(({axis: own, start, removed, inserted}) => {
    if (own !== axis || now < start) return;
    now = Math.max(now, start + removed) + inserted - removed;
  });
  return Math.min(now, MAX[axis]) - 1;
};

module.exports = {addMove, moveSpan, spanAfter, moveReference, moveRanges, moveEdge};
