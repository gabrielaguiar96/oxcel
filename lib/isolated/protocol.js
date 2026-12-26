// What the two processes of an isolated read say to each other.
//
// The server writes one frame to the standard input of the child: the request, and after it the
// bytes of the file if there is no path. The child writes frames to its file descriptor 3.
// A frame is its length (4 bytes), its kind (1 byte), and a value of v8.serialize
const v8 = require('v8');

const HEAD = 5;

const KINDS = {
  REQUEST: 1,
  // {id, name, state} of a sheet. The rows that come next are of it
  SHEET: 2,
  // [formulas without a result, number, values, number, values...]
  ROWS: 3,
  // {code, message}
  ERROR: 4,
  // nothing comes after it
  END: 5,
};

// about how much one frame of rows has
const BLOCK = 1024 * 1024;
const BLOCK_ROWS = 1000;
// A small file can have a row with the same long text in each of its 16,384 cells
const MAX_ROW = 32 * BLOCK;
// The server takes no frame that is longer: a text may need 2 bytes for each character
const MAX_FRAME = 3 * MAX_ROW;

// How the child ends when a limit is over. native/src/confine.rs has them too
const EXIT_MEMORY = 86;
const EXIT_NO_PARENT = 87;
// what the watcher in JavaScript says, that has no exit code of its own
const MEMORY_MARK = 'oxcel: over the memory limit';

const encode = (kind, value) => {
  const body = v8.serialize(value);
  const head = Buffer.allocUnsafe(HEAD);
  head.writeUInt32LE(body.length, 0);
  head[4] = kind;
  return [head, body];
};

module.exports = {
  HEAD,
  KINDS,
  BLOCK,
  BLOCK_ROWS,
  MAX_ROW,
  MAX_FRAME,
  EXIT_MEMORY,
  EXIT_NO_PARENT,
  MEMORY_MARK,
  encode,
  decode: body => v8.deserialize(body),
};
