// A small zip can hold a very big file. The size of what comes out of it has a limit, so that a
// bad file gives an error and does not take all the memory of the server.
const fs = require('fs');
const os = require('os');
const {promisify} = require('util');
const zlib = require('zlib');

const MB = 1024 * 1024;

// a longer string is not possible in Node, so ExcelJS cannot read a bigger file either
const MAX_FILE = 0x1fffffe8;

const containerMemory = () => {
  try {
    // Node 18 does not know about this file. The content may be "max"
    return +fs.readFileSync('/sys/fs/cgroup/memory.max', 'latin1') || Infinity;
  } catch (error) {
    return (process.constrainedMemory && process.constrainedMemory()) || Infinity;
  }
};

// The bytes that may come out of a zip, more than what it has. So pictures, that are packed
// already, do not count. By default 1/8 of the memory: a sheet needs about 3 times the size of its
// XML to load (13 times with ExcelJS), and the server does other things too
// To ask for it takes as long as a small file does, and a server can read many of those in a second
const KEEP_FOR = 1000;
let memory;
let askedAt = -Infinity;

const serverMemory = () => {
  const now = Date.now();
  if (!(now >= askedAt && now - askedAt < KEEP_FOR)) {
    memory = Math.min(os.totalmem(), containerMemory());
    askedAt = now;
  }
  return memory;
};

const maxTotal = () => {
  const {OXCEL_MAX_UNPACKED_MB: megabytes} = process.env;
  if (megabytes > 0) return megabytes * MB;
  return Math.min(serverMemory() / 8, 1024 * MB);
};

// These are not about what is wrong in a part of a file: nothing else of it is read either
class LimitError extends Error {
  constructor(message, code = 'OXCEL_MEMORY') {
    super(message);
    this.code = code;
  }
}

const isLimit = error =>
  error instanceof LimitError ||
  // of the options `maxRows` and `maxCols`, or of Node
  /^Max (?:row|column) count/.test(error.message) ||
  ['ERR_STRING_TOO_LONG', 'ERR_BUFFER_TOO_LARGE'].includes(error.code);

const tooBig = total => {
  const max = Math.floor(maxTotal() / MB);
  return new LimitError(
    total / MB > max
      ? `The file needs ${Math.ceil(total / MB)} MB more when unpacked, and the limit is ${max} MB. OXCEL_MAX_UNPACKED_MB changes the limit`
      : 'The file has a part that is too big for a string'
  );
};

// The limits of lib/isolated for the cells with a value: more of them is an error, never a file that
// is cut
const OVER = {
  maxSheets: max => `The file has more than ${max} sheets`,
  maxRows: max => `A sheet has more than ${max} rows`,
  maxCols: max => `A sheet has more than ${max} columns`,
  maxCells: max => `The file has more than ${max} cells`,
};

const over = (name, limits) => new LimitError(OVER[name](limits[name]), 'OXCEL_LIMIT');

// The same as `Filled` of native/src/kinds.rs
const filledCounter = limits => {
  let cells = 0;
  let rows = 0;
  let last;
  const {maxRows, maxCols, maxCells} = limits;
  return (row, col) => {
    cells++;
    if (row !== last) rows++;
    last = row;
    if (maxCols && col > maxCols) throw over('maxCols', limits);
    if (maxRows && rows > maxRows) throw over('maxRows', limits);
    if (maxCells && cells > maxCells) throw over('maxCells', limits);
  };
};

// `length` is the size of the zip
const checkSizes = (sizes, length) => {
  const total = sizes.reduce((sum, size) => sum + size, 0) - length;
  if (total > maxTotal() || sizes.some(size => size > MAX_FILE)) throw tooBig(total);
};

// For the parts of a zip that are kept as they are, one by one
const checkKept = () => {
  let kept = 0;
  return ({uncompressedSize: size = 0, compressedSize = 0} = {}) => {
    kept += Math.max(0, size - compressedSize);
    if (kept > maxTotal() || size > MAX_FILE) throw tooBig(kept);
  };
};

// For an entry of JSZip. It unpacks all of a file before it looks at the size that the zip says, and
// that may be a lie. This stops at that size, with the same error
const checkInflated = async ({_data: data}) => {
  if (!data || !data.compressedContent || data.compression.magic !== '\x08\x00') return;
  try {
    await promisify(zlib.inflateRaw)(data.compressedContent, {maxOutputLength: Math.max(data.uncompressedSize, 1)});
  } catch (error) {
    if (error.code === 'ERR_BUFFER_TOO_LARGE') throw new Error('Bug : uncompressed data size mismatch');
    // JSZip has its own words for the others
  }
};

// The first bytes of an entry of JSZip, or undefined: to look at them takes no memory, whatever the file unpacks to
const startOf = ({_data: data}) => {
  if (!data || !data.compressedContent) return undefined;
  const start = data.compressedContent.subarray(0, 1024);
  if (data.compression.magic !== '\x08\x00') return start;
  try {
    return zlib.inflateRawSync(start, {finishFlush: zlib.constants.Z_SYNC_FLUSH});
  } catch (error) {
    return undefined;
  }
};

// A stream does not keep the whole file, so only what it must keep has the limit: a row, a text or
// a small file. The function that this gives takes the size of what came, and if nothing of it and
// of what came before has to wait any longer
const holder = () => {
  const max = maxTotal();
  let held = 0;
  return (size, isDone) => {
    held = isDone ? 0 : held + size;
    if (held <= max) return;
    throw new LimitError(
      `A part of the file needs more than ${Math.floor(max / MB)} MB at once when unpacked. OXCEL_MAX_UNPACKED_MB changes the limit`
    );
  };
};

module.exports = {checkSizes, checkKept, checkInflated, startOf, holder, tooBig, over, filledCounter, isLimit, maxTotal, serverMemory, MAX_FILE};
