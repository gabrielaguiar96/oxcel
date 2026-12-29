// What the two processes of an isolated read say to each other.
//
// The server writes one frame to the standard input of the child: the request, and after it the
// bytes of the file if there is no path. The child writes frames to its file descriptor 3.
// A frame is its length (4 bytes), its kind (1 byte), and its body.
//
// A file may have taken over the child, so the server believes nothing that comes from it. The body
// is JSON: v8.deserialize makes 300 MB out of 3, and in Bun a file of the server too.
const v8 = require('v8');
const {MAX_CELLS} = require('../utils/incomplete');
const {sizeOf} = require('./values');
const kinds = require('./kinds');

const {HEAD, KINDS, SHEET_TYPES, BLOCK, BLOCK_ROWS, MAX_VALUES, check, mayBeLong, isSafe} = kinds;
const MAX_DEPTH = 8;

// ---------------------------------------------------------------------------------------------
// Values. What JSON does not have is a list whose first item says what it is

const NUMBERS = ['NaN', 'Infinity', '-Infinity', '-0'];

const pack = value => {
  if (typeof value === 'string' || typeof value === 'boolean' || value === null) return value;
  if (typeof value === 'number') {
    if (Object.is(value, -0)) return ['n', '-0'];
    return Number.isFinite(value) ? value : ['n', String(value)];
  }
  if (typeof value !== 'object') return ['u'];
  if (value instanceof Date) return ['d', value.getTime()];
  if (Array.isArray(value)) return ['a'].concat(Array.from(value, pack));
  return Object.fromEntries(Object.keys(value).map(key => [key, pack(value[key])]));
};

// a number in a list is so many holes
const packRow = values => {
  const cells = [];
  let holes = 0;
  for (let i = 0; i < values.length; i++) {
    if (i in values) {
      if (holes) cells.push([holes]);
      holes = 0;
      cells.push(pack(values[i]));
    } else holes++;
  }
  if (holes) cells.push([holes]);
  return cells;
};

const isCount = (value, min, max = Number.MAX_SAFE_INTEGER) => Number.isInteger(value) && value >= min && value <= max;

const unpack = (value, depth = 0) => {
  if (typeof value !== 'object' || value === null) return value;
  check(depth < MAX_DEPTH);
  if (!Array.isArray(value)) {
    Object.keys(value).forEach(key => {
      // to set it would change what the object is
      check(key !== '__proto__');
      value[key] = unpack(value[key], depth + 1);
    });
    return value;
  }
  const [type, own] = value;
  if (type === 'd') {
    check(value.length === 2 && (own === null || typeof own === 'number'));
    return new Date(own === null ? NaN : own);
  }
  if (type === 'a') return value.slice(1).map(item => unpack(item, depth + 1));
  if (type === 'n') {
    check(value.length === 2 && NUMBERS.includes(own));
    return Number(own);
  }
  check(type === 'u' && value.length === 1);
  return undefined;
};

const isPlainValue = value =>
  value === null ||
  ['number', 'string', 'boolean'].includes(typeof value) ||
  value instanceof Date ||
  (typeof value === 'object' && typeof value.error === 'string' && Object.keys(value).length === 1);

// The same for a row of plain values, that has no holes. It is one loop, and the list stays the same one: with a
// loop for each thing and a new list, the server needs three times as much memory. `found` gets what `counter` adds
const found = {cells: 0, bytes: 0};
const unpackPlain = (cells, i) => {
  const value = unpack(cells[i]);
  check(isPlainValue(value));
  cells[i] = value;
  return sizeOf(value);
};
const unpackPlainRow = cells => {
  check(Array.isArray(cells) && cells.length <= MAX_VALUES);
  let filled = 0;
  let bytes = cells.length * 8;
  for (let i = 0; i < cells.length; i++) {
    const cell = cells[i];
    if (cell === null) continue;
    filled++;
    if (typeof cell === 'string') bytes += cell.length;
    else {
      if (typeof cell === 'object') bytes += unpackPlain(cells, i) - 8;
      bytes += 8;
    }
  }
  found.cells = filled;
  found.bytes = bytes;
};

const unpackRow = cells => {
  check(Array.isArray(cells) && cells.length <= MAX_VALUES);
  const values = [];
  cells.forEach(cell => {
    if (Array.isArray(cell) && typeof cell[0] === 'number') {
      check(cell.length === 1 && isCount(cell[0], 1, MAX_VALUES - values.length));
      values.length += cell[0];
      return;
    }
    values.push(unpack(cell));
  });
  check(values.length <= MAX_VALUES);
  return values;
};

// ---------------------------------------------------------------------------------------------
// Frames

const frame = (kind, body) => {
  const head = Buffer.allocUnsafe(HEAD);
  head.writeUInt32LE(body.length, 0);
  head[4] = kind;
  return [head, body];
};

// the frame of a child, or undefined if the server would not take it
const encode = (kind, value) => {
  const body = Buffer.from(JSON.stringify(value));
  return mayBeLong(kind, body.length) && isSafe(body) ? frame(kind, body) : undefined;
};

const decode = body => {
  check(isSafe(body));
  return JSON.parse(body.toString());
};

// ---------------------------------------------------------------------------------------------
// How much of a file there is. The child counts to say which limit is over, and the server counts
// again. `fail` gets the name of the limit

const counter = ({maxResult, limits}, fail) => {
  let total = 0;
  let cells = 0;
  let sheets = 0;
  let rows = 0;
  const look = (name, count) => {
    if (count > limits[name]) fail(name);
  };
  const grow = size => {
    total += size;
    if (total > maxResult) fail('maxResult');
  };
  const counted = (values, filled, bytes) => {
    cells += filled;
    look('maxCells', cells);
    look('maxRows', ++rows);
    look('maxCols', values.length - 1);
    grow(bytes);
  };
  return {
    sheet(name, type) {
      rows = 0;
      if (type === SHEET_TYPES[0]) look('maxSheets', ++sheets);
      // and the object that the server makes
      grow(100 + name.length);
    },
    warnings(list) {
      grow(sizeOf(list));
    },
    // gives about how many bytes the row has. A hole has a place in memory too
    row(values) {
      let filled = 0;
      let bytes = values.length * 8;
      // it leaves the holes out
      values.forEach(value => {
        if (value === null) return;
        filled++;
        bytes += sizeOf(value);
      });
      counted(values, filled, bytes);
      return bytes;
    },
    counted,
  };
};

// What the server knows of the frames that came. It gives the value of the next one, or an error
const reader = ({maxResult, limits, isPlain, isList, isCsv, mayRefuse}) => {
  const count = counter({maxResult, limits}, () => check(false));
  let hasSheet = false;
  let hasWarnings = false;
  let hasCsv = false;
  let last = 0;

  const isText = value => typeof value === 'string';
  const isPlace = value => isText(value) && /^[A-Z]{1,3}[1-9]\d{0,6}$/.test(value);
  const toWarning = item => {
    check(item && typeof item === 'object');
    const {feature, worksheet, part, count: many, lastCell, cells, message, ...others} = item;
    check(isText(feature) && isText(message) && isCount(many, 0) && !Object.keys(others).length);
    const warning = {feature};
    if (worksheet !== undefined) {
      check(isText(worksheet));
      warning.worksheet = worksheet;
    }
    // see ../utils/incomplete.js
    if (part !== undefined) {
      check(isText(part));
      warning.part = part;
    }
    warning.count = many;
    if (lastCell !== undefined) {
      check(isPlace(lastCell));
      warning.lastCell = lastCell;
    }
    if (cells !== undefined) {
      check(Array.isArray(cells) && cells.length <= MAX_CELLS && cells.every(isPlace));
      warning.cells = cells;
    }
    warning.message = message;
    return warning;
  };

  const toRows = value => {
    check(!isList && hasSheet && Array.isArray(value) && value.length % 2 === 1);
    check(isCount(value.length, 3, 2 * BLOCK_ROWS + 1));
    const [formulasWithoutResult] = value;
    const rows = [];
    let places = 0;
    for (let i = 1; i < value.length; i += 2) {
      const number = value[i];
      check(isCount(number, last + 1));
      last = number;
      let values = value[i + 1];
      if (isPlain) {
        unpackPlainRow(values);
        count.counted(values, found.cells, found.bytes);
      } else {
        values = unpackRow(values);
        count.row(values);
      }
      places += values.length;
      check(i === 1 || places * 8 <= BLOCK);
      rows.push({number, values});
    }
    check(isCount(formulasWithoutResult, 0, places));
    return {rows, formulasWithoutResult};
  };

  return (kind, body) => {
    const value = decode(body);
    if (kind === KINDS.ROWS) return toRows(value);
    if (kind === KINDS.SHEET) {
      const [id, name, state, type] = unpack(['a'].concat(value));
      check(Array.isArray(value) && value.length === 4 && typeof name === 'string');
      check(isList ? SHEET_TYPES.includes(type) : type === SHEET_TYPES[0]);
      check([id, state].every(item => ['number', 'string', 'undefined'].includes(typeof item)));
      count.sheet(name, type);
      hasSheet = true;
      last = 0;
      return {id, name, state, type};
    }
    if (kind === KINDS.CSV) {
      check(isCsv && !isList && !hasSheet && !hasCsv && Array.isArray(value) && value.length === 2 && value.every(isText));
      hasCsv = true;
      const [delimiter, encoding] = value;
      check(delimiter.length === 1 && encoding.length < 20);
      return {delimiter, encoding};
    }
    if (kind === KINDS.ERROR) {
      check(value && isText(value.message));
      const {code, message, isPath, part} = value;
      check([code, part].every(item => item === undefined || isText(item)));
      return {code, message, isPath: isPath === true, part};
    }
    if (kind === KINDS.REFUSED) {
      check(mayRefuse && !hasSheet && !hasWarnings && isText(value));
      return value;
    }
    if (kind === KINDS.WARNINGS) {
      check(!hasSheet && !hasWarnings && Array.isArray(value));
      hasWarnings = true;
      const warnings = value.map(toWarning);
      count.warnings(warnings);
      return warnings;
    }
    check(kind === KINDS.END && (isList ? typeof value === 'boolean' : value === null));
    return value;
  };
};

module.exports = {
  ...kinds,
  encodeRequest: request => frame(KINDS.REQUEST, v8.serialize(request)),
  decodeRequest: body => v8.deserialize(body),
  encode,
  pack,
  packRow,
  counter,
  reader,
};
