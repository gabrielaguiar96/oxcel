// The process that reads the file of a stranger. ./index.js starts it. Its arguments are the memory that
// it may use and the number of the server. A bundler has to make a file of its own of this one: see the README
const fs = require('fs');
const {Readable} = require('stream');
const {Worker, isMainThread, parentPort, workerData} = require('worker_threads');
const {over} = require('../engine/limits');
const {lookAt} = require('./csv');
const {explain} = require('./other-files');
const {choose, noSheets, sheetsOf} = require('./sheets');
const {countFormulas, toPlain, withoutRepeats} = require('./values');
const {
  HEAD,
  KINDS,
  SHEET_TYPES,
  BLOCK,
  BLOCK_ROWS,
  MAX_ROW,
  MEMORY_MARK,
  EXIT_NO_PARENT,
  encode,
  decodeRequest,
  pack,
  packRow,
  counter,
} = require('./protocol');

const MB = 1024 * 1024;
const IN = 0;
const OUT = 3;
const LOOK_EVERY = 5;
const MAX_MESSAGE = 10000;

const wait = milliseconds => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, milliseconds);

// `parent` is what the server says that it is. On a busy machine it may end before this process can ask who
// its parent is, and then the answer is the one that adopted it. That may be 1, but so may a server in a container
const isGone = parent => {
  if (process.platform !== 'win32') return process.ppid !== parent;
  try {
    return !process.kill(parent, 0);
  } catch (error) {
    return error.code === 'ESRCH';
  }
};

// For the systems without the Rust engine: another thread looks at the memory and at the parent.
// The main thread cannot, because a file may keep it busy for ever
const watch = ({max, parent}) => {
  setInterval(() => {
    const isOver = process.memoryUsage.rss() > max;
    if (!isOver && !isGone(parent)) return;
    try {
      if (isOver) fs.writeSync(2, `${MEMORY_MARK}\n`);
    } finally {
      process.kill(process.pid, 'SIGKILL');
    }
  }, LOOK_EVERY);
  parentPort.postMessage('ready');
};

const NO_LIMIT = {
  feature: 'memory',
  count: 1,
  message:
    'The system refused to limit the memory of the process that reads the file. Only that process looks at its memory, every 5 ms',
};

// false if there should be a limit of the system too, and there is none
const confine = (memory, parent) => {
  const {engine} = require('../engine');
  if (engine && engine.confine) {
    return engine.confine(memory, parent);
  }
  return new Promise((resolve, reject) => {
    const worker = new Worker(process.argv[1], {
      workerData: {max: process.memoryUsage.rss() + memory, parent},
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

const overLimit = message => Object.assign(new Error(message), {code: 'OXCEL_MEMORY'});

const send = (kind, value) => {
  const frame = encode(kind, value);
  if (!frame) throw overLimit('A row or a name in the file is too big');
  frame.forEach(write);
};

// `ofProcess` are the warnings that are not about the file
const sender = ({maxResult, isPlain, limits, repeatsMerged, onlyOfCells}, ofProcess) => {
  let size = 0;
  let rows = [];
  let noResult = 0;
  const count = counter({maxResult, limits}, name => {
    if (name !== 'maxResult') throw over(name, limits);
    throw overLimit(`The rows of the file have more than ${Math.floor(maxResult / MB)} MB. maxResultMB changes the limit`);
  });
  const flush = () => {
    if (rows.length) send(KINDS.ROWS, [noResult, ...rows]);
    size = 0;
    rows = [];
    noResult = 0;
  };
  return {
    warnings(ofFile) {
      const {isAboutCells} = require('../xlsx/keep/about-cells');
      const list = [...ofProcess, ...(onlyOfCells ? ofFile.filter(isAboutCells) : ofFile)];
      if (!list.length) return;
      count.warnings(list);
      send(KINDS.WARNINGS, list);
    },
    csv({delimiter, encoding}) {
      send(KINDS.CSV, [delimiter, encoding]);
    },
    // one of `listSheets` has a type
    sheet({id, name, state, type = SHEET_TYPES[0]}) {
      flush();
      count.sheet(name, type);
      send(KINDS.SHEET, [id, name, state, type].map(pack));
    },
    add(row) {
      const {number} = row;
      const values = repeatsMerged ? row.values : withoutRepeats(row);
      if (!values.length) return;
      const own = count.row(values);
      if (own > MAX_ROW) throw overLimit(`Row ${number} has more than ${MAX_ROW / MB} MB`);
      if (size + own > BLOCK) flush();
      size += own;
      // it has holes, and `forEach` leaves them out
      values.forEach(value => {
        if (typeof value === 'object') noResult += countFormulas(value);
      });
      rows.push(number, packRow(isPlain ? Array.from(values, toPlain) : values));
      if (rows.length >= 2 * BLOCK_ROWS) flush();
    },
    flush,
  };
};

const end = (kind, value) => {
  send(kind, value);
  process.exit(0);
};

const fail = error => {
  const {code, isPath, part, message = String(error)} = error || {};
  end(KINDS.ERROR, {code, isPath, part, message: String(message).slice(0, MAX_MESSAGE)});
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

// the reader gives worksheets that have no type
const hasRows = ({type = SHEET_TYPES[0]}) => type === SHEET_TYPES[0];

const checkSheets = ({maxSheets}, sheets) => {
  if (sheets.filter(hasRows).length > maxSheets) throw over('maxSheets', {maxSheets});
};

// `bytes` is the file, if there is no path
const readCsv = async ({path, csv, sheets, limits, isList}, bytes, out) => {
  const own = [{id: 1, name: csv.sheetName || 'sheet1', state: 'visible'}];
  choose(own, sheets);
  if (isList) {
    own.forEach(out.sheet);
    return false;
  }
  const Workbook = require('../doc/workbook');
  const workbook = new Workbook();
  const {parserOptions} = csv;
  const {encoding, delimiter, warnings, open} = lookAt(bytes || path, parserOptions);
  out.warnings(warnings);
  out.csv({encoding, delimiter});
  passCsvRows(workbook, out);
  // the reader of the CSV does not look at the errors of its input
  const input = Readable.from(open()).on('error', fail);
  // no other value of `objectMode` gives rows
  const options = {...csv, parserOptions: {...parserOptions, encoding: 'utf8', delimiter, objectMode: true}};
  const sheet = await workbook.csv.read(input, options);
  sheet._passRows();
  return null;
};

const isZip = bytes => bytes[0] === 0x50 && bytes[1] === 0x4b;

const readExcel = async (request, bytes, out) => {
  const {path, sheets: wanted, limits, isList, allowIncomplete, password, isPlain, onlyOfCells} = request;
  const options = {filled: {...limits}, allowIncomplete, password, onlyCells: isPlain && onlyOfCells};
  // what the file lacks, if it is not the file that the reader gets
  let lost = [];
  let names;
  let failure;
  const changed = [];
  if (isList || wanted || limits.maxSheets) {
    if (!bytes) bytes = fs.readFileSync(path);
    const streams = isZip(bytes) ? undefined : require('../xlsx/encrypted').streamsOf(bytes);
    if (streams) {
      const {decrypt, changedWarning} = require('../xlsx/encrypted');
      const {bytes: opened, isChanged} = await decrypt(streams, password);
      bytes = opened;
      if (isChanged) changed.push(changedWarning());
    }
    let book;
    try {
      book = await sheetsOf(bytes, options);
    } catch (error) {
      // the ordinary read has the error that people know. Without one, nobody knows which sheets are wanted
      if (isList) throw error;
      failure = error;
    }
    if (book) {
      const chosen = choose(book.sheets, wanted);
      if (wanted) names = chosen.map(({name}) => name);
      checkSheets(limits, chosen);
      if (isList) {
        chosen.forEach(out.sheet);
        return book.hasMacros;
      }
      if (wanted) ({bytes, only: options.filled.only, lost = []} = await book.only(chosen));
    }
  }
  const Workbook = require('../doc/workbook');
  const workbook = new Workbook();
  await (bytes ? workbook.xlsx.load(bytes, options) : workbook.xlsx.readFile(path, options));
  const {worksheets, warnings} = workbook;
  if (!worksheets.length) throw noSheets(warnings);
  if (wanted && failure) throw failure;
  // the places count the sheets that have no rows, and these are only the others
  const chosen = choose(worksheets, names);
  checkSheets(limits, chosen);
  out.warnings([...warnings, ...lost, ...changed]);
  chosen.forEach(sheet => {
    out.sheet(sheet);
    sheet._passRows(out.add);
  });
  return null;
};

const main = async () => {
  const [memory, parent] = process.argv.slice(2).map(Number);
  if (isGone(parent)) process.exit(EXIT_NO_PARENT);
  // all the code first: the limit is for what the file needs
  require('../doc/workbook');
  require('../doc/worksheet');
  require('../doc/cell-values');
  require('../xlsx/xform/sheet/cell-xform');
  // the rows of the engines ask this too
  require('../doc/cell').keepsEmptyResults = true;
  // Node starts its threads with the first work for them. On Windows their stacks count as 32 MB, used or not
  await fs.promises.stat(process.argv[1]);
  const isKept = await confine(memory, parent);
  const request = decodeRequest(read(read(HEAD).readUInt32LE(0)));
  const bytes = request.path ? undefined : read(request.length);
  const out = sender(request, isKept === false ? [NO_LIMIT] : []);
  try {
    if (request.path) checkPath(request.path);
    // those of the file come with its rows
    if (request.isList) out.warnings([]);
    const hasMacros = await (request.isCsv ? readCsv : readExcel)(request, bytes, out);
    out.flush();
    end(KINDS.END, hasMacros);
  } catch (error) {
    fail(request.isCsv ? error : explain(error, bytes || request.path));
  }
};

if (isMainThread) main();
else watch(workerData);
