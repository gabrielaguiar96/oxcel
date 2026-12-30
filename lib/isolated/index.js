// Reads the file of a stranger in another process, with a limit for its memory and its time.
// What goes wrong there ends that process, and here it is an error with a code.
//
// Here is what most reads of a server need: `readRows` with the program of ./native.js and `Bun.spawn`. The others need
// ./frames.js too.
const path = require('path');
const {IsolatedReadError, errorOf, whyEnded, strange} = require('./errors');
const {HEAD, KINDS, mayBeLong} = require('./kinds');
const native = require('./native');
const {DEFAULTS, toBuffer, requestOf} = require('./options');
const {MAX_TIMER, places, enter, leave} = require('./places');
const PlainReader = require('./plain');

const {KEPT, keep, maxUnpacked} = native;
const MAX_WORDS = 4096;
// one byte at a time would need 100 times the memory
const MAX_PIECES = 1000;

// the end of what a process wrote before it ended
const wordsOf = async errors => {
  const decoder = new TextDecoder();
  let words = '';
  try {
    for (;;) {
      const {value} = await errors.read(); // eslint-disable-line no-await-in-loop
      if (!value) return words;
      words = (words + decoder.decode(value, {stream: true})).slice(-MAX_WORDS);
    }
  } catch (error) {
    return words;
  }
};

const ignore = () => {};
const sendTo = (stdin, parts) => {
  try {
    // how it ended says why
    parts.forEach(part => Promise.resolve(stdin.write(part)).catch(ignore));
    Promise.resolve(stdin.flush()).catch(ignore);
  } catch (error) {
    // it ended already
  }
};

// What `readRows` gives, as an async generator. It has a place, and a process, from the first `next` to the end.
//
// Bun compiles each function that a server uses often, and the memory for that is most of what a small file needs in
// the server. So with `Bun.spawn` this class does all, and not `framesOf` and `limiter`: they took 3 MB more. A
// generator took as much, because Bun needs a lot of memory to compile a long one
const NOTHING = Buffer.alloc(0);

const timeIsOver = rows =>
  rows.fail(new IsolatedReadError('OXCEL_TIMEOUT', `The file was not read in ${rows.read.timeoutMs} ms`));

// A server reads many files with the same options, so it looks at them only once: what `requestOf` made of the last
// ones, if the program may know the file
let usual;

const areUsual = options => {
  if (!usual) return false;
  const names = Object.keys(options);
  for (let i = 0; i < names.length; i++) {
    const name = names[i];
    if (options[name] !== usual.options[name] && name !== 'signal') return false;
  }
  return names.length === usual.count;
};

const remember = (read, options) => {
  const names = Object.keys(options);
  // a list may change, and stay the same one
  if (options.sheets || options.csv || !native.isFor(read.request)) return;
  usual = {...read, bytes: undefined, signal: undefined, options: {...options, signal: undefined}, count: names.length};
};

class Rows {
  constructor(source, options) {
    this.source = source;
    this.options = options;
    // another reader, if there is no `Bun.spawn` or if the program does not know the file
    this.others = undefined;
    this.child = undefined;
    this.hasPlace = false;
    this.isOver = false;
    this.failure = undefined;
    // One call at a time: how many did not end, and the last of them
    this.calls = 0;
    this.last = undefined;
    // The clock. It stands still while the caller works with the rows
    this.left = 0;
    this.since = 0;
    this.timer = undefined;
    // The bytes that came, and those that nobody took begin at `at`. `kind` is that of a frame whose head came
    this.bytes = NOTHING;
    this.at = 0;
    this.need = HEAD;
    this.kind = 0;
    // that of the last frame
    this.lastKind = 0;
    this.sheet = undefined;
    this.hasRows = true;
    this.warnings = [];
  }

  next() {
    const step = () => this.step();
    this.last = this.calls++ ? this.last.then(step, step) : this.step();
    return this.last;
  }

  return(value) {
    const end = async () => {
      try {
        await this.stop();
        return {value: await value, done: true};
      } finally {
        this.calls--;
      }
    };
    this.last = this.calls++ ? this.last.then(end, end) : end();
    return this.last;
  }

  throw(error) {
    return this.return().then(() => {
      throw error;
    });
  }

  async step() {
    try {
      if (this.isOver) return {value: undefined, done: true};
      if (!this.hasPlace) {
        this.prepare();
        if (places.queue.length || places.running >= this.read.maxProcesses) await enter(this.read, this.options.signal);
        else places.running++;
        this.hasPlace = true;
        this.start();
      } else if (this.child) this.go();
      while (this.child && !this.lastKind) {
        if (this.failure) throw this.failure;
        if (this.bytes.length - this.at < this.need) await this.fill(); // eslint-disable-line no-await-in-loop
        else {
          const block = this.look();
          if (block) {
            this.pause();
            return {value: block, done: false};
          }
        }
      }
      if (this.failure) throw this.failure;
      if (this.lastKind === KINDS.REFUSED && !this.others) {
        this.pause();
        await this.end();
        this.useOthers();
      }
      if (this.others) {
        const result = await this.others.next();
        if (!result.done) return result;
      }
      await this.stop();
      return {value: undefined, done: true};
    } catch (error) {
      await this.stop();
      throw error;
    } finally {
      this.calls--;
    }
  }

  // What is wrong in the options is an error before there is a place
  prepare() {
    const {source, options} = this;
    const isPath = typeof source === 'string';
    if (areUsual(options) && !(isPath && /\.csv$/i.test(source))) {
      this.read = usual;
      this.path = isPath ? path.resolve(source) : undefined;
      this.file = isPath ? undefined : toBuffer(source);
    } else {
      this.read = requestOf(source, options, false);
      this.path = this.read.request.path;
      this.file = this.read.bytes;
      remember(this.read, options);
    }
    const {signal} = options;
    if (signal && signal.aborted) throw signal.reason;
    this.left = this.read.timeoutMs;
  }

  start() {
    const {read, file} = this;
    const {signal} = this.options;
    const program = native.isFor(read.request) ? native.findReader() : undefined;
    if (!program || !native.canSpawn) return this.useOthers(program);
    const total = maxUnpacked(read.memory);
    if (read.total !== total) {
      read.total = total;
      read.head = native.encodeHead(read.request, total);
      read.env = keep(KEPT);
    }
    const head = native.encodeRequest(read.head, this.path, file ? file.length : 0);
    try {
      this.child = native.spawnInBun(program, read.memory, read.env, file ? 'pipe' : head);
    } catch (error) {
      // it does not start here, and the reader in JavaScript does
      return this.useOthers();
    }
    this.frames = this.child.stdout.getReader();
    // at the same time: what nobody reads stays in the memory of the server
    this.errors = this.child.stderr.getReader();
    this.words = wordsOf(this.errors);
    if (file) sendTo(this.child.stdin, [head, file]);
    if (signal) {
      this.abort = () => this.fail(signal.reason);
      signal.addEventListener('abort', this.abort, {once: true});
    }
    this.plain = new PlainReader(read.request);
    return this.go();
  }

  useOthers(program) {
    const {read, file} = this;
    const request = {...read.request, path: this.path, length: file ? file.length : undefined};
    const {framesOf, blocksOf} = require('./frames');
    this.others = blocksOf(framesOf({request, bytes: file, memory: read.memory, signal: this.options.signal}, program, this.left));
  }

  go() {
    this.since = Date.now();
    this.timer = setTimeout(timeIsOver, Math.min(Math.max(0, this.left), MAX_TIMER), this);
  }

  pause() {
    clearTimeout(this.timer);
    this.left -= Date.now() - this.since;
  }

  // its pipe closes, and what waits for a frame goes on
  fail(error) {
    this.failure = error;
    if (!this.child) return;
    this.child.kill('SIGKILL');
    // somebody else may still have that pipe
    this.errors.cancel().catch(ignore);
  }

  // Waits for bytes, but only for what the next frame needs
  async fill() {
    const {child, need} = this;
    let pieces = [];
    let has = this.bytes.length - this.at;
    if (has) pieces.push(this.bytes.subarray(this.at));
    while (has < need) {
      /* eslint-disable no-await-in-loop */
      let piece;
      try {
        ({value: piece} = await this.frames.read());
      } catch (error) {
        // the process ended before
      }
      if (!piece) {
        await child.exited;
        throw this.failure || whyEnded({code: child.exitCode, signal: child.signalCode}, await this.words);
      }
      /* eslint-enable no-await-in-loop */
      pieces.push(piece);
      has += piece.length;
      if (pieces.length > MAX_PIECES) pieces = [Buffer.concat(pieces)];
    }
    const [first] = pieces;
    this.bytes = pieces.length > 1 ? Buffer.concat(pieces) : Buffer.from(first.buffer, first.byteOffset, first.length);
    this.at = 0;
  }

  // Looks at the head of a frame, or at the rest of it. Gives a block, if there is one
  look() {
    const {bytes, at, need, kind, sheet, warnings} = this;
    this.at += need;
    if (!kind) {
      this.kind = bytes[at + 4];
      this.need = bytes.readUInt32LE(at);
      // the memory of this process is not for the child to fill
      if (!this.kind || !mayBeLong(this.kind, this.need)) throw strange();
      return undefined;
    }
    this.kind = 0;
    this.need = HEAD;
    let value;
    try {
      value = this.plain.read(kind, bytes.subarray(at, at + need));
    } catch (error) {
      throw strange();
    }
    if (kind === KINDS.PLAIN_ROWS) {
      this.hasRows = true;
      return {sheet, rows: value.rows, formulasWithoutResult: value.formulasWithoutResult, warnings};
    }
    if (kind === KINDS.WARNINGS) {
      this.warnings = value;
      return undefined;
    }
    if (kind === KINDS.ERROR) throw errorOf(value, this.read.memory);
    // a sheet without rows is there too
    const isEmpty = !this.hasRows;
    this.hasRows = false;
    if (kind === KINDS.SHEET) this.sheet = value;
    else this.lastKind = kind;
    return isEmpty ? {sheet, rows: [], formulasWithoutResult: 0, warnings} : undefined;
  }

  async end() {
    const {child, frames} = this;
    clearTimeout(this.timer);
    if (!child) return;
    this.child = undefined;
    child.kill('SIGKILL');
    // the next one starts when the memory of this one is free
    await child.exited;
    frames.cancel().catch(ignore);
    this.errors.cancel().catch(ignore);
    if (this.file) Promise.resolve(child.stdin.end()).catch(ignore);
  }

  async stop() {
    if (this.isOver) return;
    this.isOver = true;
    if (!this.hasPlace) return;
    try {
      if (this.abort) this.options.signal.removeEventListener('abort', this.abort);
      if (this.others) await this.others.return();
      await this.end();
    } finally {
      leave();
    }
  }
}

// what all async iterators have, as `Symbol.asyncIterator`
Object.setPrototypeOf(Rows.prototype, Object.getPrototypeOf(Object.getPrototypeOf(async function*() { yield 0; }).prototype));

const readRows = (source, options = {}) => new Rows(source, options);

const listSheets = async (source, options = {}) => {
  const sheets = [];
  let hasMacros;
  let warnings = [];
  const {framesOf} = require('./frames');
  const read = requestOf(source, options, true);
  if (read.signal && read.signal.aborted) throw read.signal.reason;
  await enter(read, read.signal);
  try {
    for await (const {kind, value} of framesOf(read, undefined, read.timeoutMs)) {
      if (kind === KINDS.SHEET) sheets.push(value);
      else if (kind === KINDS.WARNINGS) warnings = value;
      else hasMacros = value;
    }
  } finally {
    leave();
  }
  return {sheets, hasMacros, warnings};
};

module.exports = {IsolatedReadError, readRows, listSheets, DEFAULTS};
