const colCache = require('./col-cache');
const shared = require('./shared-formula');

const {partRx, MAX_ROW} = shared;
const CELL = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})$/i;

// The formula of a rule as it is `rows` below and `cols` to the right
const moveFormula = (formula, rows, cols) => shared.moveFormula(formula, rows, cols, true);

const LOST = '#REF!';
const RANGE_END = /:(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})(?![\w$.\\(!])/iy;

// The formula after its cells went to other places. `map(row, col, side)` gives {row, col}, or
// undefined for a cell that is not there now. For the 'start' or the 'end' of a range it gives the
// next cell that is there
const mapCells = (formula, sheetName, map) => {
  let last = '';
  let isOwn = true;
  let end;
  const isCell = cell => cell && +cell[4] <= MAX_ROW && (cell[2].length < 3 || cell[2].toUpperCase() <= 'XFD');
  const toCell = (row, col, side) => map(+row, colCache.l2n(col.toUpperCase()), side);
  const toText = ($col, $row, to) => (to ? `${$col}${colCache.n2l(to.col)}${$row}${to.row}` : LOST);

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

  const result = formula.replace(partRx, (...args) => {
    const [part] = args;
    const offset = args[args.length - 2];
    const before = formula[offset - 1];
    if (end !== undefined) {
      const text = end;
      end = undefined;
      return text;
    }
    if (before === '!') isOwn = `${last}`.toLowerCase() === sheetName.toLowerCase();
    else if (before !== ':') isOwn = true;
    // the name of a sheet, for the address after it. 'it''s' comes in two parts: 'it' and 's'
    if (part[0] !== '\'') last = part.endsWith('!') ? part.slice(0, -1) : part;
    else last = (before === '\'' ? `${last}'` : '') + part.slice(1, -1);
    if (before === ']') last = undefined;

    const cell = isOwn && CELL.exec(part);
    if (!isCell(cell)) return part;
    RANGE_END.lastIndex = offset + part.length;
    const endCell = RANGE_END.exec(formula);
    return isCell(endCell) ? toRange(cell, endCell) : toText(cell[1], cell[3], toCell(cell[4], cell[2]));
  });
  return result.replace(/#REF!:#REF!/g, LOST);
};

// true if the formula is another one in another cell
const isRelative = formula => moveFormula(formula, 1, 1) !== moveFormula(formula, 0, 0);

module.exports = {moveFormula, mapCells, isRelative};
