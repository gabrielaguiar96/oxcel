// The numbers of ./protocol.js, and what the server asks before it takes a frame. The server needs no more of that file
// for most reads, and the memory of a small read is that of its code
const HEAD = 5;

const KINDS = {
  // of v8.serialize, because an option may be anything
  REQUEST: 1,
  // [id, name, state, type] of a sheet. The rows that come next are of it
  SHEET: 2,
  // [formulas without a result, number, cells, number, cells...]
  ROWS: 3,
  // {code, message, isPath, part}
  ERROR: 4,
  // null, or for a list of the sheets whether there are macros. Nothing comes after it
  END: 5,
  // Those about the process, and the `workbook.warnings` of the file. The first frame, if there are any
  WARNINGS: 6,
  // [delimiter, encoding] of a CSV, before its rows
  CSV: 7,
  // Why the program of ./native.js does not read the file. The first frame, and the last one
  REFUSED: 8,
  // The rows of that program. No cell of them is a list or an object:
  // [formulas without a result, number, cells, number, cells..., dates, others]
  // `dates` has the places of the cells whose number is a date: the row in this frame, the column, the row...
  // `others` has those of the errors, that are texts, and of the numbers that are none, that are null
  PLAIN_ROWS: 9,
};

// as `sheet.type`. Only the first one has rows that the reader knows
const SHEET_TYPES = ['worksheet', 'chartsheet', 'dialogsheet', 'macrosheet'];

const MB = 1024 * 1024;
// about how much one frame of rows has
const BLOCK = MB;
const BLOCK_ROWS = 1000;
// A small file can have a row with the same long text in each of its 16,384 cells
const MAX_ROW = 32 * MB;
// The server takes no frame that is longer. Only one with long texts has more than SMALL_FRAME
const MAX_FRAME = 3 * MAX_ROW;
const SMALL_FRAME = 4 * MB;
const MAX_ITEMS = 1e6;
// a row and the hole before column A
const MAX_VALUES = 16385;

// How the child ends when a limit is over. native/src/confine.rs has them too
const EXIT_MEMORY = 86;
const EXIT_NO_PARENT = 87;
// what the watcher in JavaScript says, that has no exit code of its own
const MEMORY_MARK = 'oxcel: over the memory limit';

const strange = () => new Error('strange');
const check = isRight => {
  if (!isRight) throw strange();
};

// Each `{}` needs 20 times as much memory as it has bytes. A text does not
const hasFewItems = body => {
  let items = 0;
  let isText = false;
  for (let i = 0; i < body.length; i++) {
    const byte = body[i];
    if (isText) {
      if (byte === 0x5c) i++;
      else if (byte === 0x22) isText = false;
    } else if (byte === 0x22) isText = true;
    // , [ {
    else if ((byte === 0x2c || byte === 0x5b || byte === 0x7b) && ++items > MAX_ITEMS) return false;
  }
  return true;
};

const mayBeLong = (kind, length) => length <= (kind === KINDS.ROWS || kind === KINDS.PLAIN_ROWS ? MAX_FRAME : SMALL_FRAME);
const isSafe = body => body.length <= SMALL_FRAME || hasFewItems(body);

module.exports = {
  HEAD,
  KINDS,
  SHEET_TYPES,
  BLOCK,
  BLOCK_ROWS,
  MAX_ROW,
  MAX_VALUES,
  EXIT_MEMORY,
  EXIT_NO_PARENT,
  MEMORY_MARK,
  check,
  mayBeLong,
  isSafe,
};
