// The process that reads the file of a stranger. ./index.js starts it, with the memory that it may
// use as its only argument. A bundler has to make a file of its own of this one: see the README
const fs = require('fs');
const {Readable} = require('stream');
const {Worker, isMainThread, parentPort, workerData} = require('worker_threads');
const {over} = require('../engine/limits');
const {countFormulas, toPlain} = require('./values');
const {
  HEAD,
  KINDS,
  BLOCK,
  BLOCK_ROWS,
  MAX_ROW,
  MEMORY_MARK,
  EXIT_NO_PARENT,
  encode,
  decode,
} = require('./protocol');

const MB = 1024 * 1024;
const IN = 0;
const OUT = 3;
const LOOK_EVERY = 5;

const wait = milliseconds => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, milliseconds);

// For the systems without the Rust engine: another thread looks at the memory and at the parent.
// The main thread cannot, because a file may keep it busy for ever
const watch = ({max, parent}) => {
  const isGone = () => {
    if (process.platform !== 'win32') return process.ppid !== parent;
    try {
      return !process.kill(parent, 0);
    } catch (error) {
      return error.code === 'ESRCH';
    }
  };
  setInterval(() => {
    const isOver = process.memoryUsage.rss() > max;
    if (!isOver && !isGone()) return;
    try {
      if (isOver) fs.writeSync(2, `${MEMORY_MARK}\n`);
    } finally {
      process.kill(process.pid, 'SIGKILL');
    }
  }, LOOK_EVERY);
  parentPort.postMessage('ready');
};

const confine = memory => {
  const {engine} = require('../engine');
  if (engine && engine.confine) {
    engine.confine(memory);
    return undefined;
  }
  return new Promise((resolve, reject) => {
    const worker = new Worker(process.argv[1], {
      workerData: {max: process.memoryUsage.rss() + memory, parent: process.ppid},
      resourceLimits: {maxOldGenerationSizeMb: 16, maxYoungGenerationSizeMb: 2},
    });
    worker.on('error', reject).on('message', () => {
      worker.unref();
      resolve();
    });
  });
};

// The next bytes of the request. Without a stream: they go right to where they stay
const read = length => {
  const bytes = Buffer.allocUnsafeSlow(length);
  let at = 0;
  while (at < length) {
    let count;
    try {
      count = fs.readSync(IN, bytes, at, Math.min(length - at, 16 * MB), null);
    } catch (error) {
      if (error.code === 'EAGAIN') {
        wait(1);
        continue;
      }
      if (error.code !== 'EOF') throw error;
    }
    // the server is gone, or it does not want the file any longer
    if (!count) process.exit(EXIT_NO_PARENT);
    at += count;
  }
  return bytes;
};

// Waits until the server takes the bytes. So a slow server never has a lot of rows in memory
const write = bytes => {
  let at = 0;
  while (at < bytes.length) {
    try {
      at += fs.writeSync(OUT, bytes, at, bytes.length - at);
    } catch (error) {
      if (error.code === 'EPIPE' || error.code === 'EOF') process.exit(EXIT_NO_PARENT);
      if (error.code !== 'EAGAIN') throw error;
      wait(1);
    }
  }
};

const send = (kind, value) => encode(kind, value).forEach(write);

const overLimit = message => Object.assign(new Error(message), {code: 'OXCEL_MEMORY'});

// about how many bytes a value needs on its way
const sizeOf = value => {
  if (typeof value === 'string') return value.length;
  if (typeof value !== 'object' || value === null || value instanceof Date) return 8;
  let size = 8;
  Object.keys(value).forEach(key => {
    size += key.length + sizeOf(value[key]);
  });
  return size;
};

const sender = ({maxResult, isPlain, limits}) => {
  let total = 0;
  let size = 0;
  let rows = [];
  let noResult = 0;
  let rowsInSheet = 0;
  let cells = 0;
  const flush = () => {
    if (rows.length) send(KINDS.ROWS, [noResult, ...rows]);
    size = 0;
    rows = [];
    noResult = 0;
  };
  const check = (name, count) => {
    if (count > limits[name]) throw over(name, limits);
  };
  const add = ({values, number}) => {
    let own = 0;
    let formulas = 0;
    // it has holes, and `forEach` leaves them out
    values.forEach(value => {
      cells++;
      own += sizeOf(value);
      if (typeof value === 'object') formulas += countFormulas(value);
    });
    check('maxCells', cells);
    check('maxRows', ++rowsInSheet);
    check('maxCols', values.length - 1);
    if (own > MAX_ROW) throw overLimit(`Row ${number} has more than ${MAX_ROW / MB} MB`);
    // a hole needs one byte here, and eight in memory
    total += own + values.length;
    if (total > maxResult) {
      throw overLimit(`The rows of the file have more than ${Math.floor(maxResult / MB)} MB. maxResultMB changes the limit`);
    }
    own += values.length * 8;
    if (size + own > BLOCK) flush();
    size += own;
    noResult += formulas;
    rows.push(number, isPlain ? Array.from(values, toPlain) : values);
    if (rows.length >= 2 * BLOCK_ROWS) flush();
  };
  return {
    sheet({id, name, state}) {
      flush();
      rowsInSheet = 0;
      send(KINDS.SHEET, {id, name, state});
    },
    add,
    flush,
  };
};

const end = (kind, value) => {
  send(kind, value);
  process.exit(0);
};

const fail = error => {
  const {code, isPath, message = String(error)} = error || {};
  end(KINDS.ERROR, {code, isPath, message});
};

// The rows of a CSV leave while they come
const passCsvRows = (workbook, out) => {
  const addWorksheet = workbook.addWorksheet.bind(workbook);
  workbook.addWorksheet = name => {
    const sheet = addWorksheet(name);
    const rows = sheet._rows;
    let next = 0;
    const pass = to => {
      for (; next < to; next++) {
        const row = rows[next];
        rows[next] = undefined;
        if (row && row.hasValues) out.add(row);
      }
    };
    const addRow = sheet.addRow.bind(sheet);
    sheet.addRow = values => {
      try {
        addRow(values);
        // the last one says where the next one goes
        pass(rows.length - 1);
      } catch (error) {
        // the parser of the CSV would not give it to anybody
        fail(error);
      }
    };
    sheet._passRows = () => pass(rows.length);
    out.sheet(sheet);
    return sheet;
  };
};

// the error of the system says more than the one of the reader
const checkPath = path => {
  try {
    const file = fs.openSync(path, 'r');
    if (fs.fstatSync(file).isDirectory()) fs.readSync(file, Buffer.alloc(1));
    fs.closeSync(file);
  } catch (error) {
    error.isPath = true;
    throw error;
  }
};

// `bytes` is the file, if there is no path
const readFile = async ({path, isCsv, csv, limits}, bytes, out) => {
  if (path) checkPath(path);
  const Workbook = require('../doc/workbook');
  const workbook = new Workbook();
  if (isCsv) {
    passCsvRows(workbook, out);
    const sheet = await (bytes ? workbook.csv.read(Readable.from([bytes]), csv) : workbook.csv.readFile(path, csv));
    sheet._passRows();
    return;
  }
  const options = {filled: limits};
  await (bytes ? workbook.xlsx.load(bytes, options) : workbook.xlsx.readFile(path, options));
  const {worksheets} = workbook;
  if (worksheets.length > limits.maxSheets) throw over('maxSheets', limits);
  worksheets.forEach(sheet => {
    out.sheet(sheet);
    sheet._passRows(out.add);
  });
};

const main = async () => {
  // all the code first: the limit is for what the file needs
  require('../doc/workbook');
  // the engines do the same if they get `filled`
  require('../xlsx/xform/sheet/cell-xform').keepsEmptyResults = true;
  await confine(+process.argv[2]);
  const request = decode(read(read(HEAD).readUInt32LE(0)));
  const bytes = request.path ? undefined : read(request.length);
  const out = sender(request);
  try {
    await readFile(request, bytes, out);
    out.flush();
  } catch (error) {
    fail(error);
  }
  end(KINDS.END, null);
};

if (isMainThread) main();
else watch(workerData);
