// Reads the file of a stranger in another process, with a limit for its memory and its time.
// What goes wrong there ends that process, and here it is an error with a code.
const {spawn} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {maxTotal, serverMemory} = require('../engine/limits');
const {checkOptions} = require('./csv');
const native = require('./native');
const {HEAD, KINDS, EXIT_MEMORY, MEMORY_MARK, mayBeLong, encodeRequest, reader} = require('./protocol');

const MB = 1024 * 1024;
const CHILD = 'oxcel-child.js';
// of what a child writes to its standard error, the end
const MAX_WORDS = 4096;

class IsolatedReadError extends Error {
  constructor(code, message) {
    super(message);
    this.name = 'IsolatedReadError';
    this.code = code;
  }
}

const isBun = !!process.versions.bun;

// ---------------------------------------------------------------------------------------------
// The child

// The file of the child. In a bundle, `__dirname` is the folder of the bundle, or with Bun the one
// where this file was when the bundle was made
const findChild = () => {
  const {OXCEL_CHILD: own} = process.env;
  if (own) {
    const file = path.resolve(own);
    if (fs.existsSync(file)) return file;
    throw new IsolatedReadError('OXCEL_NOT_STARTED', `OXCEL_CHILD is ${own}, and there is no such file`);
  }
  const [, script = __filename] = process.argv;
  // in a server that Bun made one executable file, the scripts have no real folder
  const isInside = isBun && /\$bunfs|~BUN/.test(script);
  const found = [__dirname, path.dirname(isInside ? process.execPath : script)]
    .map(folder => path.join(folder, CHILD))
    .find(file => !/\$bunfs|~BUN/.test(file) && fs.existsSync(file));
  if (found) return found;
  throw new IsolatedReadError(
    'OXCEL_NOT_STARTED',
    `${CHILD} is not next to the server. A bundler must make a file of its own of @oxcel/exceljs/lib/isolated/${CHILD}, or OXCEL_CHILD must say where it is`
  );
};

// Only these. The others may have passwords, or change how the process starts
const KEPT = ['LANG', 'LC_ALL', 'LD_LIBRARY_PATH', 'SYSTEMROOT', 'WINDIR'];
const OURS = ['OXCEL_ENGINE', 'OXCEL_THREADS'];

const maxUnpacked = memory => Math.min(maxTotal(), memory);

const keep = isKept => Object.fromEntries(Object.entries(process.env).filter(([name]) => isKept(name)));
const isKept = name => KEPT.includes(name.toUpperCase());

const environment = memory => {
  const env = keep(name => isKept(name) || OURS.includes(name));
  // the child has another folder
  if (process.env.OXCEL_BINARY) env.OXCEL_BINARY = path.resolve(process.env.OXCEL_BINARY);
  // the dates of an Excel file are in UTC, so those of a CSV are too
  env.TZ = 'UTC';
  env.OXCEL_MAX_UNPACKED_MB = maxUnpacked(memory) / MB;
  if (process.versions.electron) env.ELECTRON_RUN_AS_NODE = '1';
  if (isBun) {
    // a server that is one executable file starts as Bun, and not as the server
    env.BUN_BE_BUN = '1';
    // no files in the folder for temporary ones
    env.BUN_RUNTIME_TRANSPILER_CACHE_PATH = '0';
    // when to collect garbage
    env.BUN_JSC_forceRAMSize = String(Math.floor(memory));
  }
  return env;
};

const flags = memory => {
  // Bun reads the passwords of an .env in the folder where it starts
  if (isBun) return [`--env-file=${os.devNull}`];
  const megabytes = memory / MB;
  return [
    `--max-old-space-size=${Math.max(16, Math.floor(megabytes))}`,
    `--max-semi-space-size=${Math.min(16, Math.max(1, Math.floor(megabytes / 32)))}`,
  ];
};

// A server that is one executable file made by Node would start itself
const isOneFile = () => {
  try {
    return require('module').createRequire(__filename)('node:sea').isSea();
  } catch (error) {
    return false;
  }
};

const start = memory => {
  const file = findChild();
  if (isOneFile()) throw new IsolatedReadError('OXCEL_NOT_STARTED', 'A single executable application has no Node for another process');
  try {
    return spawn(process.execPath, [...flags(memory), file, String(memory), String(process.pid)], {
      cwd: path.dirname(file),
      env: environment(memory),
      stdio: ['pipe', 'ignore', 'pipe', 'pipe'],
      windowsHide: true,
    });
  } catch (error) {
    throw new IsolatedReadError('OXCEL_NOT_STARTED', `The process did not start: ${error.message}`);
  }
};

const READER_CODES = ['OXCEL_MEMORY', 'OXCEL_LIMIT', 'OXCEL_PASSWORD', 'OXCEL_NO_SHEET'];
const LOOKS_LIKE_MEMORY = /out of memory|heap limit|allocation failed|memory allocation of|bad_alloc|cannot allocate|failed to allocate/i;

// what the reader said about the file
const errorOf = ({code, message, isPath, part}, memory) => {
  // The child has the lower one of two limits, and its reader knows only the name of the first
  if (code === 'OXCEL_MEMORY' && memory < maxTotal()) message = message.replace('OXCEL_MAX_UNPACKED_MB', 'memoryMB');
  // the file is not there, or this user may not read it
  if (isPath && /^E[A-Z0-9]+$/.test(code)) return new IsolatedReadError(code, message);
  if (READER_CODES.includes(code)) return new IsolatedReadError(code, message);
  // the part of the file that is damaged. Its name may have any words
  if (part !== undefined) return Object.assign(new IsolatedReadError('OXCEL_INVALID_FILE', message), {part});
  return new IsolatedReadError(LOOKS_LIKE_MEMORY.test(message) ? 'OXCEL_MEMORY' : 'OXCEL_INVALID_FILE', message);
};

// why a child ended before its last frame
const whyEnded = ({code, signal, error}, words) => {
  if (error) return new IsolatedReadError('OXCEL_NOT_STARTED', `The process did not start: ${error.message}`);
  const isMemory =
    code === EXIT_MEMORY ||
    words.includes(MEMORY_MARK) ||
    LOOKS_LIKE_MEMORY.test(words) ||
    // Linux does this when the machine or the container has no memory left
    signal === 'SIGKILL' ||
    // V8 and JavaScriptCore stop like this, without a word, when the system gives them no memory
    (!words && (signal === 'SIGTRAP' || signal === 'SIGILL'));
  if (isMemory) return new IsolatedReadError('OXCEL_MEMORY', 'The file needs more memory than the limit');
  const how = signal ? `with ${signal}` : `with exit code ${code}`;
  return new IsolatedReadError('OXCEL_CRASHED', `The process that read the file ended ${how}`);
};

// ---------------------------------------------------------------------------------------------
// The frames of a child, one by one. It takes from the pipe only what the next frame needs

const strange = () => new IsolatedReadError('OXCEL_CRASHED', 'The process that read the file sent something that nobody knows');

const MAX_PIECES = 1000;

class Frames {
  // `read` gives the value of a frame, or an error if it is not right
  constructor(stream, read) {
    this.stream = stream;
    this.read = read;
    this.pieces = [];
    this.length = 0;
    this.wanted = HEAD;
    this.isOver = false;
    stream.on('data', piece => {
      this.pieces.push(piece);
      this.length += piece.length;
      // one byte at a time would need 100 times the memory
      if (this.pieces.length > MAX_PIECES) this.pieces = [Buffer.concat(this.pieces)];
      this.look();
    });
    const end = () => {
      this.isOver = true;
      this.look();
    };
    stream.on('end', end).on('close', end).on('error', end);
    stream.pause();
  }

  look() {
    if (this.length < this.wanted && !this.isOver) return;
    this.stream.pause();
    if (this.resolve) this.resolve();
    this.resolve = undefined;
  }

  // undefined if the pipe ends first
  async take(length) {
    this.wanted = length;
    if (this.length < length && !this.isOver) {
      await new Promise(resolve => {
        this.resolve = resolve;
        this.stream.resume();
      });
    }
    if (this.length < length) return undefined;
    const all = this.pieces.length === 1 ? this.pieces[0] : Buffer.concat(this.pieces);
    this.pieces = all.length > length ? [all.slice(length)] : [];
    this.length = all.length - length;
    return all.slice(0, length);
  }

  async next() {
    const head = await this.take(HEAD);
    if (!head) return undefined;
    const length = head.readUInt32LE(0);
    const kind = head[4];
    // the memory of this process is not for the child to fill
    if (!mayBeLong(kind, length)) throw strange();
    const body = await this.take(length);
    if (!body) return undefined;
    try {
      return {kind, value: this.read(kind, body)};
    } catch (error) {
      throw strange();
    }
  }
}

// ---------------------------------------------------------------------------------------------
// The limits of a read

// Calls `onFail` once, with an error: when the time is over, or on an abort. The clock stands still
// while the caller works with the rows
const limiter = (timeoutMs, signal, onFail) => {
  let left = timeoutMs;
  let timer;
  let since;
  const abort = () => onFail(signal.reason);
  if (signal) signal.addEventListener('abort', abort, {once: true});
  const limit = {
    go() {
      since = Date.now();
      timer = setTimeout(
        () => onFail(new IsolatedReadError('OXCEL_TIMEOUT', `The file was not read in ${timeoutMs} ms`)),
        // a longer time does not fit in a timer, and would end at once
        Math.min(Math.max(0, left), 2 ** 31 - 1)
      );
    },
    pause() {
      clearTimeout(timer);
      left -= Date.now() - since;
    },
    stop() {
      clearTimeout(timer);
      if (signal) signal.removeEventListener('abort', abort);
    },
  };
  limit.go();
  if (signal && signal.aborted) abort();
  return limit;
};

// How many children at the same time, and who waits for a place
let running = 0;
const queue = [];

const letIn = () => {
  while (queue.length && running < queue[0].max) {
    running++;
    queue.shift().resolve();
  }
};

const leave = () => {
  running--;
  letIn();
};

const enter = async (max, timeoutMs, signal) => {
  let limit;
  try {
    await new Promise((resolve, reject) => {
      const place = {max, resolve};
      queue.push(place);
      letIn();
      limit = limiter(timeoutMs, signal, error => {
        const at = queue.indexOf(place);
        // it is in already
        if (at < 0) return;
        queue.splice(at, 1);
        letIn();
        const isTime = error.code === 'OXCEL_TIMEOUT';
        const text = `There was no place for one more process in ${timeoutMs} ms. maxProcesses is ${max}`;
        reject(isTime ? new IsolatedReadError('OXCEL_BUSY', text) : error);
      });
    });
  } finally {
    limit.stop();
  }
};

// ---------------------------------------------------------------------------------------------
// The read

const DEFAULTS = {
  // more than what an empty process needs, that is 40 to 70 MB
  memoryMB: Math.max(64, Math.min(512, Math.floor(serverMemory() / 4 / MB))),
  timeoutMs: 30000,
  maxProcesses: 2,
};

const LIMITS = ['maxSheets', 'maxRows', 'maxCols', 'maxCells'];

const OPTIONS = [
  ...Object.keys(DEFAULTS),
  ...LIMITS,
  'maxResultMB',
  'signal',
  'values',
  'format',
  'csv',
  'sheets',
  'allowIncomplete',
  'password',
  'repeatMerged',
  'warnings',
];
// a list of the sheets has no rows
const LIST_OPTIONS = [...Object.keys(DEFAULTS), 'maxSheets', 'signal', 'format', 'csv', 'allowIncomplete', 'password'];

const positive = (options, name) => {
  const {[name]: value = DEFAULTS[name]} = options;
  if (value === undefined && LIMITS.includes(name)) return undefined;
  if (typeof value !== 'number' || !(value > 0)) throw new TypeError(`${name} must be a number above 0`);
  return value;
};

const toBuffer = source => {
  if (Buffer.isBuffer(source)) return source;
  if (ArrayBuffer.isView(source)) return Buffer.from(source.buffer, source.byteOffset, source.byteLength);
  if (source instanceof ArrayBuffer) return Buffer.from(source);
  throw new TypeError('The file must be a path, a Buffer, a Uint8Array or an ArrayBuffer');
};

const isSheet = sheet => typeof sheet === 'string' || (Number.isInteger(sheet) && sheet > 0);

// the request for the child
const requestOf = (source, options, isList) => {
  // a limit with a wrong name would be no limit
  const known = isList ? LIST_OPTIONS : OPTIONS;
  const unknown = Object.keys(options).find(name => !known.includes(name));
  if (unknown) throw new TypeError(`${isList ? 'listSheets' : 'readRows'} has no option ${unknown}`);
  const {format, csv, sheets, values, allowIncomplete, password, maxResultMB = positive(options, 'memoryMB')} = options;
  const {repeatMerged = true, warnings} = options;
  checkOptions(csv);
  if (![undefined, true, false].includes(allowIncomplete)) throw new TypeError('allowIncomplete must be true or false');
  if (password !== undefined && typeof password !== 'string') throw new TypeError('password must be a text');
  if (typeof repeatMerged !== 'boolean') throw new TypeError('repeatMerged must be true or false');
  if (![undefined, 'cells'].includes(warnings)) throw new TypeError('warnings must be "cells", or not there');
  if (![undefined, 'plain'].includes(values)) throw new TypeError('values must be "plain", or not there');
  if (![undefined, 'excel', 'csv'].includes(format)) throw new TypeError('format must be "excel" or "csv"');
  if (sheets !== undefined && !(Array.isArray(sheets) && sheets.length && sheets.every(isSheet))) {
    throw new TypeError('sheets must be a list of names, or of places from 1');
  }
  const isPath = typeof source === 'string';
  const bytes = isPath ? undefined : toBuffer(source);
  // Only the name or the caller says that a file is a CSV. Every broken file would be one too
  const isCsv = format ? format === 'csv' : isPath && /\.csv$/i.test(source);
  const request = {
    isCsv,
    isList,
    sheets,
    maxResult: positive({maxResultMB}, 'maxResultMB') * MB,
    isPlain: values === 'plain',
    repeatsMerged: repeatMerged,
    onlyOfCells: warnings === 'cells',
    allowIncomplete,
    password,
    limits: Object.fromEntries(LIMITS.map(name => [name, positive(options, name)])),
    csv: isCsv ? {...csv} : undefined,
    ...(isPath ? {path: path.resolve(source)} : {length: bytes.length}),
  };
  try {
    // the frame. The bytes of the file go after it
    return {request, frame: encodeRequest(request), bytes};
  } catch (error) {
    // a function
    throw new TypeError(`An option cannot go to another process: ${error.message}`);
  }
};

// How to read a file: with the program of ./native.js if it may know it, and in JavaScript
const waysOf = ({request, frame, bytes}, memory) => {
  const own = bytes ? [bytes] : [];
  const js = {request, start: () => start(memory), parts: () => [...frame, ...own], framesOf: child => child.stdio[3]};
  const file = native.isFor(request) ? native.findReader() : undefined;
  if (!file) return [js];
  return [
    {
      request: {...request, mayRefuse: true},
      start() {
        try {
          return native.start(file, memory, keep(isKept));
        } catch (error) {
          return undefined;
        }
      },
      parts: () => [native.encodeRequest(request, maxUnpacked(memory)), ...own],
      framesOf: child => child.stdout,
    },
    js,
  ];
};

// The frames of a child, up to its last one
async function* framesOf(source, options, isList) {
  const {signal} = options;
  const memory = positive(options, 'memoryMB') * MB;
  const timeoutMs = positive(options, 'timeoutMs');
  const ways = waysOf(requestOf(source, options, isList), memory);
  if (signal && signal.aborted) throw signal.reason;
  await enter(positive(options, 'maxProcesses'), timeoutMs, signal);

  let child;
  let ended;
  let failure;
  let limit;
  // One that did not start has no number, and for the system a signal to it would be one to all the processes
  // around this one, and to this one too
  const kill = () => {
    if (child && child.pid) child.kill('SIGKILL');
  };
  const stop = async () => {
    if (!child) return;
    kill();
    // the next one starts when the memory of this one is free
    await ended;
    child.stdio.forEach(stream => stream && stream.destroy());
    child = undefined;
  };
  try {
    // its pipe closes, and what waits for a frame goes on
    limit = limiter(timeoutMs, signal, error => {
      failure = error;
      kill();
    });
    for (const way of ways) {
      const isLast = way === ways[ways.length - 1];
      /* eslint-disable no-await-in-loop */
      await stop();
      if (failure) throw failure;
      child = way.start();
      if (!child) continue;
      let words = '';
      const own = child;
      ended = new Promise(resolve => {
        own.on('exit', (code, by) => resolve({code, signal: by}));
        own.on('error', error => resolve({error}));
      });
      if (!child.pid) {
        // it may not start here, and the other one does
        if (!isLast) continue;
        throw whyEnded(await ended, '');
      }
      // the child may end before it has the whole file. How it ended says why
      child.stdin.on('error', () => {});
      child.stderr.on('error', () => {});
      child.stderr.on('data', text => {
        words = (words + text).slice(-MAX_WORDS);
      });
      way.parts().forEach(part => own.stdin.write(part));

      const frames = new Frames(way.framesOf(child), reader(way.request));
      for (;;) {
        const frame = await frames.next();
        const how = frame ? undefined : await ended;
        if (failure) throw failure;
        if (how) throw whyEnded(how, words);
        if (frame.kind === KINDS.REFUSED) break;
        if (frame.kind === KINDS.ERROR) throw errorOf(frame.value, memory);
        limit.pause();
        yield frame;
        if (failure) throw failure;
        if (frame.kind === KINDS.END) return;
        limit.go();
      }
      /* eslint-enable no-await-in-loop */
    }
  } finally {
    if (limit) limit.stop();
    await stop();
    leave();
  }
}

async function* readRows(source, options = {}) {
  let sheet;
  let hasRows = true;
  // what each block has besides its rows
  const same = {warnings: []};
  for await (const {kind, value} of framesOf(source, options, false)) {
    if (kind === KINDS.WARNINGS) same.warnings = value;
    else if (kind === KINDS.CSV) same.csv = value;
    else {
      const isRows = kind === KINDS.ROWS;
      // a sheet without rows is there too
      if (isRows || !hasRows) yield {sheet, ...(isRows ? value : {rows: [], formulasWithoutResult: 0}), ...same};
      hasRows = isRows;
      if (kind === KINDS.SHEET) sheet = value;
    }
  }
}

const listSheets = async (source, options = {}) => {
  const sheets = [];
  let hasMacros;
  let warnings = [];
  for await (const {kind, value} of framesOf(source, options, true)) {
    if (kind === KINDS.SHEET) sheets.push(value);
    else if (kind === KINDS.WARNINGS) warnings = value;
    else hasMacros = value;
  }
  return {sheets, hasMacros, warnings};
};

module.exports = {IsolatedReadError, readRows, listSheets, DEFAULTS};
