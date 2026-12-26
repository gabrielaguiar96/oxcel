const shared = require('./shared-formula');
const {parse} = require('./references');

// The formula of a rule as it is `rows` below and `cols` to the right
const moveFormula = (formula, rows, cols) => shared.moveFormula(formula, rows, cols, true);

// The formula after its cells went to other places. `map(row, col, side)` gives {row, col}, or
// undefined for a cell that is not there now. For the 'start' or the 'end' of a range it gives the
// next cell that is there
const mapCells = (formula, sheetName, map) => {
  const own = sheetName.toLowerCase();
  const moved = parse(formula).map(ref => {
    const {sheet, row, col, endRow, endCol, isRange} = ref;
    if ((sheet !== undefined && sheet !== own) || row === undefined || col === undefined) return ref;
    let start = map(row, col, isRange ? 'start' : undefined);
    let stop = isRange ? map(endRow, endCol, 'end') : start;
    if (!start || !stop || start.row > stop.row || start.col > stop.col) {
      // it is only the other way round if both cells are there
      start = map(row, col);
      stop = map(endRow, endCol);
      if (!start || !stop) return undefined;
      [start, stop] = [
        {row: Math.min(start.row, stop.row), col: Math.min(start.col, stop.col)},
        {row: Math.max(start.row, stop.row), col: Math.max(start.col, stop.col)},
      ];
    }
    return ref.withEnds('row', start.row, stop.row).withEnds('column', start.col, stop.col);
  });
  return moved.text;
};

// true if the formula is another one in another cell
const isRelative = formula => moveFormula(formula, 1, 1) !== moveFormula(formula, 0, 0);

module.exports = {moveFormula, mapCells, isRelative};
