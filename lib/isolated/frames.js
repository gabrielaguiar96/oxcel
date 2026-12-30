// The frames of a child, for all reads that ./index.js does not do itself with `Bun.spawn`. Most of these are of the
// child in JavaScript, that reads every file. It loads with the first of them
const {spawn} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {IsolatedReadError, errorOf, whyEnded, strange} = require('./errors');
const native = require('./native');
const {MB} = require('./options');
const {limiter} = require('./places');
const PlainReader = require('./plain');
const {NodeProcess} = require('./process');
const {HEAD, KINDS, mayBeLong, encodeRequest, reader} = require('./protocol');

const {KEPT, keep, maxUnpacked} = native;
const CHILD = 'oxcel-child.js';
const isBun = !!process.versions.bun;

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

const OURS = ['OXCEL_ENGINE', 'OXCEL_THREADS'];

const environment = memory => {
  const env = keep([...KEPT, ...OURS]);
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
    const child = spawn(process.execPath, [...flags(memory), file, String(memory), String(process.pid)], {
      cwd: path.dirname(file),
      env: environment(memory),
      stdio: ['pipe', 'ignore', 'pipe', 'pipe'],
      windowsHide: true,
    });
    return new NodeProcess(child, 3);
  } catch (error) {
    throw new IsolatedReadError('OXCEL_NOT_STARTED', `The process did not start: ${error.message}`);
  }
};

// ---------------------------------------------------------------------------------------------
// The read

// How to read a file: with the program of ./native.js if it may know it, and in JavaScript
class NativeWay {
  constructor(file, request, bytes, memory) {
    this.file = file;
    this.memory = memory;
    this.reader = new PlainReader(request);
    this.parts = [native.encodeRequest(native.encodeHead(request, maxUnpacked(memory)), request.path, request.length)];
    if (bytes) this.parts.push(bytes);
  }

  // undefined if it does not start here
  start() {
    try {
      const [file, ...args] = native.argsOf(this.file, this.memory);
      const options = {cwd: path.dirname(file), env: keep(KEPT), stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true};
      const child = new NodeProcess(spawn(file, args, options), 1);
      if (!child.pid) return undefined;
      child.send(this.parts);
      return child;
    } catch (error) {
      return undefined;
    }
  }

  read(kind, body) {
    return this.reader.read(kind, body);
  }
}

class JsWay {
  constructor(request, bytes, memory) {
    this.memory = memory;
    this.reader = reader(request);
    try {
      // the frame. The bytes of the file go after it
      this.parts = encodeRequest(request);
    } catch (error) {
      // a function
      throw new TypeError(`An option cannot go to another process: ${error.message}`);
    }
    if (bytes) this.parts.push(bytes);
  }

  start() {
    const child = start(this.memory);
    if (child.pid) child.send(this.parts);
    return child;
  }

  read(kind, body) {
    return this.reader(kind, body);
  }
}

// The frames of a child, up to its last one. Who calls has a place for it. With a `file` it is that program
async function* framesOf({request, bytes, memory, signal}, file, timeoutMs) {
  let way = file ? new NativeWay(file, request, bytes, memory) : new JsWay(request, bytes, memory);
  let child;
  let failure;
  let limit;
  const kill = () => child && child.kill();
  const stop = async () => {
    if (!child) return;
    kill();
    // the next one starts when the memory of this one is free
    await child.ended;
    child.close();
    child = undefined;
  };
  try {
    // its pipe closes, and what waits for a frame goes on
    limit = limiter(timeoutMs, signal, error => {
      failure = error;
      kill();
    });
    for (;;) {
      /* eslint-disable no-await-in-loop */
      await stop();
      if (failure) throw failure;
      child = way.start();
      if (child && !child.pid) throw whyEnded(await child.ended, '');
      // the frames, one by one. It takes from the pipe only what the next one needs
      while (child) {
        const head = await child.take(HEAD);
        const kind = head && head[4];
        const length = head && head.readUInt32LE(0);
        // the memory of this process is not for the child to fill
        if (head && !mayBeLong(kind, length)) throw strange();
        const body = head && (await child.take(length));
        const how = body ? undefined : await child.ended;
        if (failure) throw failure;
        if (how) throw whyEnded(how, child.words());
        let value;
        try {
          value = way.read(kind, body);
        } catch (error) {
          throw strange();
        }
        if (kind === KINDS.REFUSED) break;
        if (kind === KINDS.ERROR) throw errorOf(value, memory);
        limit.pause();
        yield {kind, value};
        if (failure) throw failure;
        if (kind === KINDS.END) return;
        limit.go();
      }
      // the program does not start here, or it does not know the file
      way = new JsWay(request, bytes, memory);
      /* eslint-enable no-await-in-loop */
    }
  } finally {
    if (limit) limit.stop();
    await stop();
  }
}

async function* blocksOf(frames) {
  let sheet;
  let hasRows = true;
  // what each block has besides its rows
  const same = {warnings: []};
  for await (const {kind, value} of frames) {
    if (kind === KINDS.WARNINGS) same.warnings = value;
    else if (kind === KINDS.CSV) same.csv = value;
    else {
      const isRows = kind === KINDS.ROWS || kind === KINDS.PLAIN_ROWS;
      // a sheet without rows is there too
      if (isRows || !hasRows) yield {sheet, ...(isRows ? value : {rows: [], formulasWithoutResult: 0}), ...same};
      hasRows = isRows;
      if (kind === KINDS.SHEET) sheet = value;
    }
  }
}

module.exports = {framesOf, blocksOf};
