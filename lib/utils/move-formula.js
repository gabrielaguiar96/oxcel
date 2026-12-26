// texts, names of sheets, parts of a table, A:A and everything that could be the address of a cell
// eslint-disable-next-line max-len
const PARTS = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]?|(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![\w.(!])|[\w$.\\]+[(!]?/gi;
const CELL = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})$/i;
const MAX_ROW = 1048576;
const MAX_COL = 16384;

const toNumber = letters => {
  let number = 0;
  for (let i = 0; i < letters.length; i++) number = (number * 26) + (letters.toUpperCase().charCodeAt(i) - 64);
  return number;
};

const toLetters = number => {
  let letters = '';
  for (; number > 0; number = Math.floor((number - 1) / 26)) {
    letters = String.fromCharCode(65 + ((number - 1) % 26)) + letters;
  }
  return letters;
};

// Excel goes on at the other side of the sheet
const add = (position, step, max) => ((((position - 1 + step) % max) + max) % max) + 1;

// The formula as it is `rows` below and `cols` to the right: `B2` is `B4` two rows below
const moveFormula = (formula, rows, cols) => {
  const moveCol = (fixed, letters) => fixed + (fixed ? letters : toLetters(add(toNumber(letters), cols, MAX_COL)));
  return formula.replace(PARTS, (part, $a, a, $b, b) => {
    if (a) return `${moveCol($a, a)}:${moveCol($b, b)}`;
    const [, $col, col, $row, row] = CELL.exec(part) || [];
    // a name, a function, or a number
    if (!col || toNumber(col) > MAX_COL || +row > MAX_ROW) return part;
    return `${moveCol($col, col)}${$row}${$row ? row : add(+row, rows, MAX_ROW)}`;
  });
};

const LOST = '#REF!';
const RANGE_END = /:(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})(?![\w$.\\(!])/iy;

// The formula after its cells went to other places. `map(row, col, side)` gives {row, col}, or
// undefined for a cell that is not there now. For the 'start' or the 'end' of a range it gives the
// next cell that is there
const mapCells = (formula, sheetName, map) => {
  let last = '';
  let isOwn = true;
  let end;
  const toCell = (row, col, side) =>
    toNumber(col) > MAX_COL || +row > MAX_ROW ? {row: +row, col: toNumber(col)} : map(+row, toNumber(col), side);
  const toText = ($col, $row, to) => (to ? `${$col}${toLetters(to.col)}${$row}${to.row}` : LOST);

  const toRange = (cell, endCell) => {
    let start = toCell(cell[4], cell[2], 'start');
    let stop = toCell(endCell[4], endCell[2], 'end');
    const isLost = !start || !stop || start.row > stop.row || start.col > stop.col;
    if (isLost) {
      // it is only the other way round if both cells are there
      start = toCell(cell[4], cell[2]);
      stop = toCell(endCell[4], endCell[2]);
      if (start && stop) {
        [start, stop] = [
          {row: Math.min(start.row, stop.row), col: Math.min(start.col, stop.col)},
          {row: Math.max(start.row, stop.row), col: Math.max(start.col, stop.col)},
        ];
      } else {
        start = stop = undefined;
      }
    }
    end = toText(endCell[1], endCell[3], stop);
    return toText(cell[1], cell[3], start);
  };

  const result = formula.replace(PARTS, (...args) => {
    const [part] = args;
    const offset = args[args.length - 2];
    const before = formula[offset - 1];
    if (end !== undefined) {
      const text = end;
      end = undefined;
      return text;
    }
    if (before === '!') isOwn = last === sheetName;
    else if (before !== ':') isOwn = true;
    // the name of a sheet, for the address after it
    const name = part.endsWith('!') ? part.slice(0, -1) : part;
    last = name[0] === '\'' ? name.slice(1, -1).replace(/''/g, '\'') : name;
    if (before === ']') last = undefined;

    const cell = isOwn && CELL.exec(part);
    if (!cell) return part;
    RANGE_END.lastIndex = offset + part.length;
    const endCell = RANGE_END.exec(formula);
    return endCell ? toRange(cell, endCell) : toText(cell[1], cell[3], toCell(cell[4], cell[2]));
  });
  return result.replace(/#REF!:#REF!/g, LOST);
};

// true if the formula is another one in another cell
const isRelative = formula => moveFormula(formula, 1, 1) !== formula;

module.exports = {moveFormula, mapCells, isRelative};
