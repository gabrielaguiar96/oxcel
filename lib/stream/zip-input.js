/* global FinalizationRegistry */
/* eslint-disable max-classes-per-file, no-await-in-loop, no-bitwise */
// Reads the files of a zip in the order in which they are there, from a stream or from the disk.
const fs = require('fs');
const os = require('os');
const path = require('path');
const {PassThrough} = require('stream');
const {promisify} = require('util');
const {inflateRawSync} = require('zlib');
const uuid = require('../utils/uuid');
// not from the engine: the original code needs it too
const {TextReader} = require('../engine/js-stream');
const {holder, isLimit} = require('../engine/limits');
const {encodingOf, decoderOf, toUtf8} = require('../xlsx/encoding');

const readFd = promisify(fs.read);
const writeFd = promisify(fs.write);
const openFd = promisify(fs.open);
const closeFd = promisify(fs.close);
const fstat = promisify(fs.fstat);

const NOTHING = Buffer.alloc(0);
const CHUNK = 1 << 16;
const STORED_CHUNK = 1 << 19; // when it does not get larger
const MAX = 0xffffffff;
// A part that is no larger than this, compressed and not, is unpacked at once. It takes less time than to wait
// for another thread
const SMALL = 1 << 15;
const SMALL_CONTENT = 1 << 20;
// compressed bytes that are enough for the start of a part, where its encoding is
const START = 1 << 12;

const FILE = 0x04034b50;
const DESCRIPTOR = 0x08074b50;
const DIRECTORY = 0x02014b50;
const DIRECTORY_END = 0x06054b50;
const BIG_DIRECTORY_END = 0x06064b50;
const SIGNATURES = [FILE, DIRECTORY, DIRECTORY_END, BIG_DIRECTORY_END];

// Bytes in order. `next` of the classes below gives some of them, or null after the last ones
class Source {
  constructor() {
    this.left = NOTHING; // came already
  }

  async chunk() {
    const {left} = this;
    if (!left.length) return this.next();
    this.left = NOTHING;
    return left;
  }

  // puts them back
  back(bytes) {
    if (bytes.length) this.left = this.left.length ? Buffer.concat([bytes, this.left]) : bytes;
  }

  // the next `count` bytes without taking them, or fewer if there are no more
  async peek(count) {
    if (this.left.length < count) {
      const chunks = [this.left];
      let {length} = this.left;
      while (length < count) {
        const chunk = await this.next();
        if (!chunk) break;
        chunks.push(chunk);
        ({length} = {length: length + chunk.length});
      }
      this.left = Buffer.concat(chunks);
    }
    return this.left.subarray(0, count);
  }

  async take(count) {
    const bytes = await this.peek(count);
    if (bytes.length < count) throw new Error('FILE_ENDED');
    this.left = this.left.subarray(count);
    return bytes;
  }

  async skip(count) {
    while (count > 0) {
      const chunk = await this.chunk();
      if (!chunk) throw new Error('FILE_ENDED');
      if (chunk.length > count) this.back(chunk.subarray(count));
      count -= chunk.length;
    }
  }
}

class StreamSource extends Source {
  constructor(stream) {
    super();
    this.stream = stream;
    // this works for any kind of stream, and it does not end the one of the user
    this.pass = new PassThrough();
    this.onError = error => this.pass.destroy(error);
    this.onClose = () => {
      if (stream.destroyed && !stream.readableEnded && !this.pass.writableEnded) {
        this.pass.destroy(new Error('The stream was closed before its end'));
      }
    };
    stream.on('error', this.onError);
    stream.on('close', this.onClose);
    stream.pipe(this.pass);
    this.chunks = this.pass[Symbol.asyncIterator]();
    // it may be over since before this
    if (stream.readableEnded) this.pass.end();
    else if (stream.destroyed) this.onClose();
  }

  async next() {
    const {value, done} = await this.chunks.next();
    return done ? null : value;
  }

  close() {
    if (this.pass.destroyed) return;
    this.stream.unpipe(this.pass);
    this.pass.destroy();
    // the listener for errors stays: nobody else may have one
    this.stream.removeListener('close', this.onClose);
  }

  // The end of the zip is not yet the end of the stream, and somebody may wait for that
  finish() {
    this.close();
    this.stream.resume();
  }
}

class FileSource extends Source {
  // `size` is where to stop
  constructor(fd, position = 0, size = Infinity) {
    super();
    this.fd = fd;
    this.size = CHUNK; // to read at a time
    this.position = position;
    this.end = position + size;
  }

  async next() {
    const length = Math.min(this.size, this.end - this.position);
    if (length <= 0) return null;
    const buffer = Buffer.allocUnsafeSlow(length);
    const {bytesRead} = await readFd(this.fd, buffer, 0, length, this.position);
    this.position += bytesRead;
    return bytesRead ? buffer.subarray(0, bytesRead) : null;
  }

  // where the next byte comes from
  get at() {
    return this.position - this.left.length;
  }

  async skip(count) {
    if (count <= this.left.length) {
      this.left = this.left.subarray(count);
      return;
    }
    this.position += count - this.left.length;
    this.left = NOTHING;
    const {size} = await fstat(this.fd);
    if (this.position > size) throw new Error('FILE_ENDED');
  }

  close() {}

  finish() {}
}

const sizesIn = (extra, size, packed) => {
  let at = 0;
  while (at + 4 <= extra.length) {
    const next = at + 4 + extra.readUInt16LE(at + 2);
    if (extra.readUInt16LE(at) === 1) {
      at += 4;
      if (size === MAX && at + 8 <= extra.length) {
        size = Number(extra.readBigUInt64LE(at));
        at += 8;
      }
      if (packed === MAX && at + 8 <= extra.length) packed = Number(extra.readBigUInt64LE(at));
      break;
    }
    at = next;
  }
  return {size, packed};
};

// {place of a file: its compressed size} from the end of the zip. Many files say their size only
// after their content, and with this there is no need to unpack them to find that. If the end is
// unusual this gives nothing, and that works too
const readDirectory = async fd => {
  const sizes = new Map();
  try {
    const {size: total} = await fstat(fd);
    const length = Math.min(total, 0xffff + 22);
    const tail = Buffer.alloc(length);
    await readFd(fd, tail, 0, length, total - length);
    const end = tail.lastIndexOf('PK\x05\x06', undefined, 'latin1');
    if (end < 0 || end + 22 > length) return sizes;
    const count = tail.readUInt16LE(end + 10);
    const size = tail.readUInt32LE(end + 12);
    const offset = tail.readUInt32LE(end + 16);
    if (offset === MAX || offset + size !== total - length + end || size > 1 << 24) return sizes;

    const bytes = Buffer.alloc(size);
    await readFd(fd, bytes, 0, size, offset);
    let at = 0;
    for (let i = 0; i < count; i++) {
      if (bytes.readUInt32LE(at) !== DIRECTORY) return new Map();
      const packed = bytes.readUInt32LE(at + 20);
      const place = bytes.readUInt32LE(at + 42);
      if (packed !== MAX && place !== MAX) sizes.set(place, packed);
      at += 46 + bytes.readUInt16LE(at + 28) + bytes.readUInt16LE(at + 30) + bytes.readUInt16LE(at + 32);
    }
    return sizes;
  } catch (error) {
    return new Map();
  }
};

const writeAll = async (fd, bytes) => {
  for (let at = 0; at < bytes.length; ) {
    const {bytesWritten} = await writeFd(fd, bytes, at, bytes.length - at);
    at += bytesWritten;
  }
};

const contentOf = async entry => {
  const chunks = [];
  const hold = holder();
  const small = await entry.small();
  if (small) {
    hold(small.length, false);
    return toUtf8(small);
  }
  for await (const {after} of entry.blocks(isStored => new TextReader(isStored))) {
    hold(after.length, false);
    chunks.push(after);
  }
  return Buffer.concat(chunks);
};

// One file of the zip. `packed` is its compressed size, or undefined if only its content says
// where it ends
class Entry {
  constructor(source, {name, isStored, packed}) {
    this.source = source;
    this.path = name;
    this.isStored = isStored;
    this.left = packed; // bytes that are still in the source
    this.used = 0;
    this.sure = 0;
    this.reader = null;
    this.open = null; // makes a reader
    this.text = null; // of a part that is not UTF-8: {decoder, reader}
    this.rest = null; // bytes that the reader wants again
    this.ready = []; // blocks that nobody took yet
    this.isDone = false;
    this.isInUse = false;
    this.error = null;
    this.isDamaged = false;
    this.busy = Promise.resolve();
    source.size = isStored ? STORED_CHUNK : CHUNK;
  }

  async _chunk() {
    const {rest} = this;
    this.rest = null;
    if (rest) return rest;
    if (this.left === undefined && this.isStored) await this._findEnd();
    if (this.left === 0) return NOTHING;
    const chunk = await this.source.chunk();
    if (!chunk) throw new Error('FILE_ENDED');
    if (this.left === undefined && !this.isStored) return chunk;
    const mine = chunk.subarray(0, this.left === undefined ? this.sure : this.left);
    this.source.back(chunk.subarray(mine.length));
    if (this.left !== undefined) this.left -= mine.length;
    return mine;
  }

  // A file that is not compressed and says its size only after it. This finds its last bytes, or
  // how many bytes are not the last ones
  async _findEnd() {
    for (let count = 16; ; count *= 2) {
      await this.source.peek(count);
      const bytes = this.source.left;
      const at = bytes.indexOf('PK\x07\x08', 0, 'latin1');
      if (at === 0 && bytes.length >= 12) {
        if (bytes.readUInt32LE(8) === this.used % (MAX + 1)) this.left = 0;
        else this.sure = 1;
        return;
      }
      this.sure = at < 0 ? bytes.length - 3 : at;
      if (this.sure > 0) return;
      if (bytes.length < count) throw new Error('FILE_ENDED');
    }
  }

  async _read(see) {
    if (this.isDone) return;
    try {
      const chunk = await this._chunk();
      // an error of the input is another one
      this.isDamaged = true;
      let block = await this.reader.read(chunk);
      if (this.open) {
        // the first one. Its rows are wrong if the part is not UTF-8, so it comes again
        const decoder = decoderOf(encodingOf(block.before || block.after));
        if (decoder) {
          this.text = {decoder, reader: this.open(true)};
          this.reader = new TextReader(this.isStored);
          block = await this.reader.read(chunk);
        }
        this.open = null;
      }
      const {text} = this;
      if (text) await this._readText(block);
      this.isDamaged = false;
      const rest = chunk.subarray(block.used);
      this.used += block.used;
      if (see) await see(chunk.subarray(0, block.used));
      else if (!text) this.ready.push(block);
      if (!block.isEnd) {
        if (rest.length) this.rest = rest;
      } else {
        // in a bad file there may be more after the end of the compressed data
        if (this.left === undefined) this.source.back(rest);
        else await this.source.skip(this.left);
        this.isDone = true;
      }
    } catch (error) {
      this.error = error;
      this.isDone = true;
    }
  }

  // the blocks of a part that is not UTF-8, from its text
  async _readText({after, isEnd}) {
    const {decoder, reader} = this.text;
    let bytes = Buffer.from(decoder.decode(after || NOTHING, {stream: !isEnd}));
    while (bytes.length) {
      const block = await reader.read(bytes);
      this.ready.push(block);
      bytes = bytes.subarray(block.used);
    }
    // no bytes say that there are no more
    if (isEnd) this.ready.push(await reader.read(NOTHING));
  }

  // makes one more block ready, after the ones that are on their way
  _more(see) {
    this.busy = this.busy.then(() => this._read(see));
    return this.busy;
  }

  // The whole content of a small part, or undefined. Then `blocks` has it, or knows what is wrong
  async small() {
    const {left, source} = this;
    if (!left || left > SMALL || this.reader || this.isDone) return undefined;
    const bytes = await source.peek(left);
    if (bytes.length < left) return undefined;
    let content;
    try {
      content = this.isStored ? Buffer.from(bytes) : inflateRawSync(bytes, {maxOutputLength: SMALL_CONTENT});
    } catch (error) {
      return undefined;
    }
    await source.skip(left);
    this.used = left;
    this.left = 0;
    this.isDone = true;
    return content;
  }

  // The blocks that a reader makes, see engine/types.js. While one is in use, the next one is on
  // its way. `open(isStored)` gives the reader
  async *blocks(open) {
    if (this.isDone) return;
    this.reader = open(this.isStored);
    this.open = open;
    this.isInUse = true;
    try {
      // the first bytes of a stream may be too few to know the encoding
      const {source, left} = this;
      if (source.left.length < START) await source.peek(left === undefined ? START : Math.min(left, START));
      for (;;) {
        while (!this.ready.length && !this.isDone) await this._more();
        if (!this.ready.length) break;
        const block = this.ready.shift();
        if (!this.ready.length) this._more();
        yield block;
      }
      if (this.error) throw this.error;
    } finally {
      this.isInUse = false;
      this.ready = [];
    }
  }

  // the whole file
  content() {
    return contentOf(this);
  }

  // The text of a part that is only a help. A damaged one is the same as an empty one
  async textOrNothing() {
    try {
      return (await this.content()).toString();
    } catch (error) {
      // the next file of the zip is not far, or nobody knows where it is
      if (isLimit(error) || !this.isDamaged || this.left === undefined) throw error;
      this.error = null;
      const {left} = this;
      this.left = 0;
      await this.source.skip(left);
      return '';
    }
  }

  // Goes to the end. If somebody still reads the file, the blocks wait for them
  async skip() {
    await this.busy;
    if (!this.isDone && !this.isInUse) {
      if (this.left !== undefined) {
        this.isDone = true;
        await this.source.skip(this.left);
        return;
      }
      if (this.reader) (this.text || this).reader.stop();
      else this.reader = new TextReader(this.isStored);
    }
    while (!this.isDone) {
      await this._more();
      if (!this.isInUse) this.ready = [];
    }
    if (this.error) throw this.error;
  }

  // Puts the compressed bytes in a file
  async save(fd) {
    if (this.left === undefined) {
      this.reader = new TextReader(this.isStored);
      while (!this.isDone) await this._more(bytes => writeAll(fd, bytes));
      if (this.error) throw this.error;
      return;
    }
    while (this.left) {
      const chunk = await this._chunk();
      await writeAll(fd, chunk);
      this.used += chunk.length;
    }
    this.isDone = true;
  }
}

// if nobody reads a file that waits, this closes it
const forgotten =
  typeof FinalizationRegistry === 'undefined' ? null : new FinalizationRegistry(fd => fs.close(fd, () => {}));

// A file of the zip to read after the others, also when the zip is closed
class LaterEntry {
  constructor({name, isStored}) {
    this.path = name;
    this.isStored = isStored;
  }

  async *blocks(open) {
    const fd = await this.open();
    try {
      const {path: name, isStored, start, packed} = this;
      yield* new Entry(new FileSource(fd, start, packed), {name, isStored, packed}).blocks(open);
    } finally {
      await closeFd(fd);
    }
  }

  small() {
    return undefined;
  }

  content() {
    return contentOf(this);
  }
}

class EntryInFile extends LaterEntry {
  constructor(entry, filename, start, packed) {
    super(entry);
    Object.assign(this, {filename, start, packed});
  }

  open() {
    return openFd(this.filename, 'r');
  }

  close() {}
}

class EntryInTemp extends LaterEntry {
  async fill(entry) {
    this.start = 0;
    this.temp = path.join(os.tmpdir(), `oxcel-${uuid()}`);
    this.fd = await openFd(this.temp, 'wx+', 0o600);
    // from now on it goes away with its last user, also if the process dies
    await promisify(fs.unlink)(this.temp).catch(() => {});
    if (forgotten) forgotten.register(this, this.fd, this);
    await entry.save(this.fd);
    this.packed = entry.used;
  }

  // the caller of this closes it, and nobody can read it again
  async open() {
    const {fd} = this;
    if (fd === undefined) throw new Error('This sheet was read already');
    this.fd = undefined;
    if (forgotten) forgotten.unregister(this);
    return fd;
  }

  async close() {
    if (this.fd !== undefined) await closeFd(await this.open());
  }
}

class ZipInput {
  // `filename` if the stream is one that reads that file. Then this takes only its fd: it can go
  // back and forth in the file, and whoever has the stream can still destroy it
  constructor(stream, filename) {
    this.stream = stream;
    this.filename = filename;
    this.source = null;
  }

  async _open() {
    const {stream} = this;
    if (this.filename === undefined) {
      this.source = new StreamSource(stream);
      return;
    }
    if (typeof stream.fd !== 'number') {
      await new Promise((resolve, reject) => {
        stream.once('open', resolve);
        stream.once('error', reject);
      });
    }
    this.source = new FileSource(stream.fd);
    this.sizes = await readDirectory(stream.fd);
  }

  // Each one has to be read, skipped or put aside before the next
  async *entries() {
    if (!this.source) await this._open();
    const {source} = this;
    for (;;) {
      const place = source.at;
      const signature = (await source.take(4)).readUInt32LE(0);
      if (signature === DIRECTORY || signature === DIRECTORY_END || signature === BIG_DIRECTORY_END) {
        source.back(Buffer.from([0x50, 0x4b, signature >> 16, signature >> 24]));
        await this._end();
        return;
      }
      if (signature !== FILE) throw new Error(`invalid signature: 0x${signature.toString(16)}`);
      const header = await source.take(26);
      const flags = header.readUInt16LE(2);
      const name = (await source.take(header.readUInt16LE(22))).toString();
      const extra = await source.take(header.readUInt16LE(24));
      let {packed} = sizesIn(extra, header.readUInt32LE(18), header.readUInt32LE(14));
      const isLate = !!(flags & 8);
      if (isLate && !packed) packed = this.sizes ? this.sizes.get(place) : undefined;

      const isStored = header.readUInt16LE(4) === 0;
      const entry = new Entry(source, {name, isStored, packed});
      entry.start = source.at;
      yield entry;
      await entry.skip();
      if (isLate) await this._skipDescriptor();
    }
  }

  // It has or has not a signature, and sizes of 4 or 8 bytes
  async _skipDescriptor() {
    const bytes = await this.source.peek(28);
    const sizes = bytes.length > 4 && bytes.readUInt32LE(0) === DESCRIPTOR ? [16, 24] : [12, 20, 0];
    const size = sizes.find(
      length => length + 4 <= bytes.length && SIGNATURES.includes(bytes.readUInt32LE(length))
    );
    await this.source.take(size === undefined ? sizes[0] : size);
  }

  // a zip that is cut in its directory is an error
  async _end() {
    let last = NOTHING;
    for (;;) {
      const chunk = await this.source.chunk();
      if (!chunk) throw new Error('FILE_ENDED');
      const bytes = Buffer.concat([last, chunk]);
      const at = bytes.indexOf('PK\x05\x06', 0, 'latin1');
      if (at >= 0) {
        this.source.back(bytes.subarray(at));
        const comment = (await this.source.take(22)).readUInt16LE(20);
        await this.source.take(comment);
        this.source.finish();
        return;
      }
      last = bytes.subarray(-3);
    }
  }

  // Puts an entry aside. Its `blocks` can come at any time after this
  async later(entry) {
    const {path: name, isStored} = entry;
    if (this.filename !== undefined) {
      const {start, left} = entry;
      await entry.skip();
      return new EntryInFile({name, isStored}, this.filename, start, left === undefined ? entry.used : left);
    }
    const saved = new EntryInTemp({name, isStored});
    try {
      await saved.fill(entry);
    } catch (error) {
      await saved.close();
      throw error;
    }
    return saved;
  }

  close() {
    if (this.source) this.source.close();
    if (this.filename !== undefined) this.stream.destroy();
  }
}

module.exports = ZipInput;
