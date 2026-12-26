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

// true if the formula is another one in another cell
const isRelative = formula => moveFormula(formula, 1, 1) !== formula;

module.exports = {moveFormula, isRelative};
