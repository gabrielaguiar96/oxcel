/* eslint-disable max-classes-per-file, no-bitwise, no-await-in-loop */
// Writes a zip while its files are still being made. The options are those of archiver.
const {EventEmitter} = require('events');
const fs = require('fs');
const {Readable} = require('stream');
const {combine, packPiece} = require('../engine/zip');
const {engine} = require('../engine');
const StringBuf = require('../utils/string-buf');

const MAX = 0xffffffff;
const MAX_SHORT = 0xffff;
// characters that wait for more before they are packed
const FULL = 1 << 16;
// How many ms the text and the rows of a file may wait for more. A download that gets nothing for
// long is cut
const LONG = 500;
// pieces that may wait before the caller should stop for a while
const MANY = 4;

const dosTime = (date, isLocal) => {
  const get = name => date[`get${isLocal ? '' : 'UTC'}${name}`]();
  const day = ((get('FullYear') - 1980) << 25) | ((get('Month') + 1) << 21) | (get('Date') << 16);
  return day | (get('Hours') << 11) | (get('Minutes') << 5) | (get('Seconds') >> 1);
};

const record = (signature, fields) => {
  const bytes = Buffer.alloc(4 + fields.reduce((sum, [size]) => sum + size, 0));
  bytes.write(signature, 0, 'latin1');
  let at = 4;
  fields.forEach(([size, value]) => {
    if (size === 2) bytes.writeUInt16LE(value, at);
    else if (size === 4) bytes.writeUInt32LE(value, at);
    else bytes.writeBigUInt64LE(BigInt(value), at);
    at += size;
  });
  return bytes;
};

// How to compress. Without a level it is 1, as in archiver
const settings = options => {
  const zlib = {level: 1, ...options.zlib};
  if (options.level >= 0) zlib.level = options.level;
  if (typeof zlib.level !== 'number') zlib.level = 1;
  const isStored = !!options.store || (zlib.level === 0 && !options.forceZip64);
  // the engine knows only the level
  const isKnown = Object.keys(zlib).length === 1 && Number.isInteger(zlib.level) && zlib.level >= 1 && zlib.level <= 9;
  return {isStored, zlib, level: isStored ? 0 : zlib.level, engine: isStored || isKnown ? engine : null};
};

// One file in the zip: a list of pieces, that are packed at the same time and written in order
class Entry extends EventEmitter {
  constructor(name, zip) {
    super();
    this.name = name;
    this.zip = zip;
    this.packing = zip.packing;
    this.pieces = [];
    this.isEnded = false;
    this._before = '';
    this._sheet = null;
    this._after = '';
    this._wake = null;
    this._timer = null;
    this._late = null;
  }

  // the calls of a stream, for text only
  write(data) {
    const text = data instanceof StringBuf ? data.toBuffer().toString() : data.toString();
    if (this._sheet) this._after += text;
    else {
      this._before += text;
      if (this._before.length > FULL) this._flush(false);
    }
    return true;
  }

  end(data) {
    if (data !== undefined) this.write(data);
    this._flush(true);
    this.emit('finish');
  }

  pause() {
    return this;
  }

  // if this can take packed rows
  get takesRows() {
    return !!this.packing.engine;
  }

  // Rows of a sheet, from SheetPacker. The last ones wait for the text after them, so that a small
  // sheet is one piece
  writeRows(sheet, isLast) {
    this._sheet = sheet;
    if (!isLast) this._flush(false);
  }

  // packs what is here, without a wait for more
  flush() {
    if (this._before) this._flush(false);
  }

  // if `sendLater` has something
  get isSending() {
    return this._timer !== null || this._late !== null;
  }

  // Calls `send` after some time, or later, when what it sends can leave. If the zip is busy with
  // something else, it can as well wait for more
  sendLater(send) {
    if (this.isSending || this.zip.destroyed) return;
    this._timer = setTimeout(() => {
      this._timer = null;
      // Only the zip calls it then, and no clock: nothing may hold a workbook that nobody commits
      if (this._wake && !this.pieces.length) send();
      else this._late = send;
    }, LONG);
    // nobody waits for a file without a commit
    this._timer.unref();
  }

  // it is sent, or there is no need
  sendNoMore() {
    clearTimeout(this._timer);
    this._timer = this._late = null;
  }

  // a Buffer or {strings}, and nothing else
  pack(data) {
    this._add(data, true);
  }

  _flush(isLast) {
    const {_before: before, _sheet: sheet, _after: after} = this;
    this._before = this._after = '';
    this._sheet = null;
    this._add(sheet ? {head: before, tail: after, sheet} : Buffer.from(before), isLast);
  }

  _add(data, isLast) {
    const {packing} = this;
    // nobody will take it
    if (this.zip.destroyed) return;
    const piece = Buffer.isBuffer(data)
      ? packPiece(data, packing, isLast)
      : packing.engine.piece({name: this.name, data}, packing, isLast);
    // the zip looks at it later
    piece.catch(() => {});
    this.pieces.push(piece);
    this.isEnded = isLast;
    if (this._wake) this._wake();
  }

  // the next piece, or undefined after the last one
  async next() {
    if (this._late && !this.pieces.length && !this.isEnded) {
      const send = this._late;
      this._late = null;
      send();
    }
    while (!this.pieces.length && !this.isEnded) {
      await new Promise(resolve => {
        this._wake = resolve;
      });
    }
    this._wake = null;
    const piece = this.pieces.shift();
    this.zip.pieceIsGone();
    return piece;
  }
}

class ZipOutput extends Readable {
  constructor(options) {
    super({highWaterMark: 1024 * 1024});
    this.options = options || {};
    this.packing = settings(this.options);
    this.offset = 0;
    this._entries = []; // that wait
    this._directory = [];
    this._isLast = false;
    this._isBusy = false;
    this._resume = null;
    this._current = null; // the entry on its way out
    this._waiting = []; // who waits until there is room
  }

  // If many pieces wait here that could be on their way. Those of a file after one that is still
  // open do not count: a wait for them would never end
  get isFull() {
    const {_current: current, _entries: entries} = this;
    if (!current || this.destroyed) return false;
    let count = current.pieces.length;
    let {isEnded} = current;
    // as for most rows
    if (!isEnded) return count >= MANY;
    for (let i = 0; isEnded && count < MANY && i < entries.length; i++) {
      count += entries[i].pieces.length;
      ({isEnded} = entries[i]);
    }
    return count >= MANY;
  }

  async waitForDrain() {
    while (this.isFull) {
      await new Promise(resolve => this._waiting.push(resolve));
    }
  }

  // the Entry that gave it calls this
  pieceIsGone() {
    this._waiting.splice(0).forEach(resolve => resolve());
  }

  // if `append` can take {strings}
  get takesStrings() {
    return !!this.packing.engine;
  }

  // A new file, to write to
  open(name) {
    name = name.replace(/\\/g, '/').replace(/^(\.\.\/|\/)+/, '');
    const entry = new Entry(name, this);
    this._entries.push(entry);
    this._pump();
    return entry;
  }

  // `data` is a string, bytes or {strings}
  append(data, {name}) {
    this.open(name).pack(typeof data === 'string' ? Buffer.from(data) : data);
    return this;
  }

  // As in archiver, a file that is not there is no error
  file(filename, {name}) {
    const entry = this.open(name);
    fs.promises.readFile(filename).then(
      data => entry.pack(data),
      error => {
        entry.isMissing = true;
        entry.pack(Buffer.alloc(0));
        this.emit('warning', error);
      }
    );
    return this;
  }

  // no more files
  finalize() {
    this._isLast = true;
    this._pump();
  }

  _destroy(error, callback) {
    [this._current, ...this._entries].forEach(entry => {
      if (!entry) return;
      entry.pieces = [];
      entry.sendNoMore();
    });
    this._entries = [];
    this.pieceIsGone();
    if (this._resume) this._resume();
    callback(error);
  }

  _read() {
    if (this._resume) this._resume();
  }

  async _put(bytes) {
    if (this.destroyed) throw new Error('The zip was destroyed');
    this.offset += bytes.length;
    if (!this.push(bytes)) {
      await new Promise(resolve => {
        this._resume = resolve;
      });
      this._resume = null;
    }
  }

  async _pump() {
    if (this._isBusy || this.destroyed) return;
    this._isBusy = true;
    try {
      while (this._entries.length) {
        this._current = this._entries.shift();
        await this._putEntry(this._current);
      }
      if (this._isLast) {
        this._isBusy = false;
        this._isLast = false;
        await this._putDirectory();
        this.push(null);
        return;
      }
    } catch (error) {
      this.destroy(error);
    }
    this._isBusy = false;
  }

  async _putEntry(entry) {
    const {isStored} = this.packing;
    let piece = await entry.next();
    if (entry.isMissing) return;

    const {offset} = this;
    const {name} = entry;
    const nameBytes = Buffer.from(name);
    const isUtf8 = nameBytes.length !== name.length;
    const method = isStored ? 0 : 8;
    const time = dosTime(new Date(), this.options.forceLocalTime) >>> 0;
    let {crc, size} = piece;
    let packed = piece.data.length;
    // all is known about a file of one piece. The others say it at their end
    const isKnown = entry.isEnded && !entry.pieces.length && size < MAX && packed < MAX;
    const flags = (isUtf8 ? 0x800 : 0) | (isKnown ? 0 : 8);
    const zero = isKnown ? 1 : 0;
    await this._put(
      Buffer.concat([
        record('PK\x03\x04', [[2, 20], [2, flags], [2, method], [4, time], [4, crc * zero], [4, packed * zero], [4, size * zero], [2, nameBytes.length], [2, 0]]),
        nameBytes,
      ])
    );
    await this._put(piece.data);

    for (;;) {
      piece = await entry.next();
      if (!piece) break;
      crc = combine(crc, piece.crc, piece.size);
      size += piece.size;
      packed += piece.data.length;
      await this._put(piece.data);
    }

    const isBig = size > MAX || packed > MAX;
    if (!isKnown) {
      const bytes = isBig ? 8 : 4;
      await this._put(record('PK\x07\x08', [[4, crc], [bytes, packed], [bytes, size]]));
    }

    const isBigEntry = isBig || offset > MAX;
    const extra = isBigEntry ? [[2, 1], [2, 24], [8, size], [8, packed], [8, offset]] : [];
    const fit = value => (isBigEntry ? MAX : value);
    this._directory.push(
      record('PK\x01\x02', [[2, 0x032d], [2, isBigEntry ? 45 : 20], [2, flags], [2, method], [4, time], [4, crc], [4, fit(packed)], [4, fit(size)], [2, nameBytes.length], [2, isBigEntry ? 28 : 0], [2, 0], [2, 0], [2, 0], [4, 0x81a40020], [4, fit(offset)]]),
      nameBytes,
      isBigEntry ? record('', extra).subarray(4) : Buffer.alloc(0)
    );
  }

  async _putDirectory() {
    const {offset, options} = this;
    const count = this._directory.length / 3;
    const directory = Buffer.concat(this._directory);
    const {length} = directory;
    await this._put(directory);

    const isBig = options.forceZip64 || count > MAX_SHORT || length > MAX || offset > MAX;
    if (isBig) {
      await this._put(
        Buffer.concat([
          record('PK\x06\x06', [[8, 44], [2, 45], [2, 45], [4, 0], [4, 0], [8, count], [8, count], [8, length], [8, offset]]),
          record('PK\x06\x07', [[4, 0], [8, offset + length], [4, 1]]),
        ])
      );
    }
    const comment = Buffer.from(options.comment || '');
    await this._put(
      Buffer.concat([
        record('PK\x05\x06', [[2, 0], [2, 0], [2, isBig ? MAX_SHORT : count], [2, isBig ? MAX_SHORT : count], [4, isBig ? MAX : length], [4, isBig ? MAX : offset], [2, comment.length]]),
        comment,
      ])
    );
  }
}

module.exports = ZipOutput;
