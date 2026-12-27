/* eslint-disable max-classes-per-file, no-bitwise */
// Reads a zip that the engines do not take, or any zip for the original code and for a browser.
// What opens, what does not and the messages are those of JSZip 3.10, whose rules these are:
//   JSZip, (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso, MIT license
// It believes the directory at the end of the file and nothing of what is before each file, looks at no crc,
// and takes what is before and after the zip.
const crc32 = require('./crc32');
const {inflate, startOf} = require('./flate');
const {readBytes, isStream} = require('./any-bytes');

const FILE = 'PK\x03\x04';
const FOLDER = 'PK\x01\x02';
const END = 'PK\x05\x06';
const BIG_END = 'PK\x06\x06';
const BIG_LOCATOR = 'PK\x06\x07';

const MAX_SHORT = 0xffff;
const MAX = -1;

const STORED = '\0\0';
const DEFLATED = '\x08\0';

const pretty = text =>
  Array.from(text, char => `\\x${char.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')}`).join('');

class Reader {
  constructor(bytes) {
    this.bytes = bytes;
    this.at = 0;
    this.zero = 0; // where the zip starts
  }

  go(at) {
    const {length} = this.bytes;
    if (length < this.zero + at || at < 0) {
      throw new Error(`End of data reached (data length = ${length}, asked index = ${at}). Corrupted zip ?`);
    }
    this.at = at;
  }

  // gives the place in `bytes` of the ones that it skips
  skip(count) {
    const from = this.zero + this.at;
    this.go(this.at + count);
    return from;
  }

  byte() {
    return this.bytes[this.skip(1)];
  }

  short() {
    return this.bytes.readUInt16LE(this.skip(2));
  }

  // With a sign: no file in memory has 2 GB, and a number that says so is an error
  long() {
    return this.bytes.readInt32LE(this.skip(4));
  }

  // 8 bytes, and the same about the size
  big() {
    return this.bytes.readInt32LE(this.skip(8));
  }

  take(size) {
    const from = this.skip(size);
    return this.bytes.slice(from, from + size);
  }

  text(size) {
    return this.take(size).toString('latin1');
  }

  isAt(at, signature) {
    const before = this.at;
    this.go(at);
    const is = this.text(4) === signature;
    this.at = before;
    return is;
  }

  // the last place of a signature, or -1
  last(signature) {
    return this.bytes.lastIndexOf(signature, undefined, 'latin1');
  }
}

// {offset, count} of the directory. It also finds where the zip starts
const readEnd = reader => {
  const end = reader.last(END);
  if (end < 0) {
    throw new Error(
      reader.isAt(0, FILE)
        ? 'Corrupted zip: can\'t find end of central directory'
        : 'Can\'t find end of central directory : is this a zip file ? If it is, see https://stuk.github.io/jszip/documentation/howto/read_zip.html'
    );
  }
  reader.go(end + 4);
  const shorts = [reader.short(), reader.short(), reader.short(), reader.short()];
  let count = shorts[3];
  let size = reader.long();
  let offset = reader.long();
  reader.skip(reader.short()); // the comment

  let expected = offset + size;
  if (shorts.includes(MAX_SHORT) || size === MAX || offset === MAX) {
    const locator = reader.last(BIG_LOCATOR);
    if (locator < 0) throw new Error('Corrupted zip: can\'t find the ZIP64 end of central directory locator');
    reader.go(locator + 8);
    let bigEnd = reader.big();
    if (reader.long() > 1) throw new Error('Multi-volumes zip are not supported');
    if (!reader.isAt(bigEnd, BIG_END)) {
      bigEnd = reader.last(BIG_END);
      if (bigEnd < 0) throw new Error('Corrupted zip: can\'t find the ZIP64 end of central directory');
    }
    reader.go(bigEnd + 4);
    const sizeOfEnd = reader.big();
    reader.skip(20); // versions, disks and the files on this disk
    count = reader.big();
    size = reader.big();
    offset = reader.big();
    expected = offset + size + 20 + 12 + sizeOfEnd;
  }

  const before = end - expected;
  if (before < 0) throw new Error(`Corrupted zip: missing ${-before} bytes.`);
  reader.zero = before;
  return {offset, count};
};

// {number: bytes}
const readExtra = (reader, length) => {
  const end = reader.at + length;
  const fields = {};
  while (reader.at + 4 < end) {
    const id = reader.short();
    fields[id] = reader.take(reader.short());
  }
  reader.go(end);
  return fields;
};

// what the directory says about a file
const readEntry = reader => {
  const madeBy = reader.short() >> 8;
  reader.skip(2);
  const flags = reader.short();
  const method = reader.text(2);
  reader.skip(4); // the date
  const crc = reader.long();
  let packed = reader.long();
  let size = reader.long();
  const nameLength = reader.short();
  const extraLength = reader.short();
  const commentLength = reader.short();
  reader.skip(4);
  const attributes = reader.long();
  let offset = reader.long();
  if (flags & 1) throw new Error('Encrypted zip are not supported');

  reader.skip(nameLength);
  const extra = readExtra(reader, extraLength);
  if (extra[1]) {
    const big = new Reader(extra[1]);
    if (size === MAX) size = big.big();
    if (packed === MAX) packed = big.big();
    if (offset === MAX) offset = big.big();
  }
  reader.skip(commentLength);
  return {madeBy, flags, method, crc, packed, size, extra, attributes, offset};
};

const nameOf = (raw, {flags, extra}) => {
  const field = extra[0x7075];
  if (!(flags & 0x800) && field) {
    const reader = new Reader(field);
    // the second one if somebody gave the file another name later
    if (reader.byte() === 1 && reader.long() === (crc32(raw) | 0)) return field.toString('utf8', 5);
  }
  return raw.toString();
};

// without `.`, `..` and `//`, so that no name goes out of the zip
const resolve = path => {
  const parts = [];
  const all = path.split('/');
  all.forEach((part, i) => {
    if (part === '.' || (part === '' && i !== 0 && i !== all.length - 1)) return;
    if (part === '..') parts.pop();
    else parts.push(part);
  });
  return parts.join('/');
};

const isFolder = (name, {madeBy, attributes}) =>
  !!(attributes & 0x10) || name.endsWith('/') || (madeBy === 3 && !!((attributes >> 16) & 0x4000));

const NOTHING = Buffer.alloc(0);

class Entry {
  constructor(name, dir, {method, crc, packed, size}, content) {
    this.name = name;
    this.dir = dir;
    this.isStored = method === STORED;
    this._data = {compressedSize: packed, uncompressedSize: size, crc32: crc, compressedContent: content};
  }

  // `type` is 'string' or 'nodebuffer'
  async async(type) {
    const bytes = await this._unpack();
    return type === 'string' ? bytes.toString() : bytes;
  }

  // The first bytes, or undefined. To look at them takes no memory, whatever the file unpacks to
  async start() {
    const {compressedContent: content} = this._data;
    return this.isStored ? content.slice(0, 1024) : startOf(content);
  }

  async _unpack() {
    const {uncompressedSize: size, compressedContent: content} = this._data;
    if (this.dir || !size) return NOTHING;
    let bytes;
    // a copy, so that a small picture does not keep the whole file in memory
    if (this.isStored) bytes = content.length === size ? Buffer.from(content) : undefined;
    else bytes = await inflate(content, size);
    if (!bytes) throw new Error('Bug : uncompressed data size mismatch');
    return bytes;
  }
}

// {files: {name: Entry}}. `data` is anything that has bytes, or a promise of it
const load = async data => {
  if (isStream(data)) throw new Error('JSZip can\'t accept a stream when loading a zip file.');
  const reader = new Reader(await readBytes('the loaded zip file', data));
  const {offset, count} = readEnd(reader);

  const entries = [];
  reader.go(offset);
  while (reader.text(4) === FOLDER) entries.push(readEntry(reader));
  // some, but not all, is no error
  if (count && !entries.length) {
    throw new Error(`Corrupted zip or bug: expected ${count} records in central dir, got 0`);
  }

  const files = Object.create(null);
  let names = 0;
  entries.forEach(entry => {
    reader.go(entry.offset);
    const signature = reader.text(4);
    if (signature !== FILE) {
      throw new Error(`Corrupted zip or bug: unexpected signature (${pretty(signature)}, expected ${pretty(FILE)})`);
    }
    reader.skip(22);
    const nameLength = reader.short();
    const extraLength = reader.short();
    const raw = reader.take(nameLength);
    // many entries with one long name take a lot of time, and no program writes that
    names += nameLength;
    if (names > reader.bytes.length) throw new Error('Corrupted zip: the names are longer than the file');
    reader.skip(extraLength);
    if (entry.packed === MAX || entry.size === MAX) {
      throw new Error(
        'Bug or corrupted zip : didn\'t get enough information from the central directory (compressedSize === -1 || uncompressedSize === -1)'
      );
    }
    if (entry.method !== STORED && entry.method !== DEFLATED) {
      throw new Error(
        `Corrupted zip : compression ${pretty(entry.method)} unknown (inner file : ${raw.toString('latin1')})`
      );
    }
    const content = reader.take(entry.packed);
    const written = nameOf(raw, entry);
    const dir = isFolder(written, entry);
    let name = resolve(written);
    if (dir && !name.endsWith('/')) name += '/';
    // of two with one name, the last
    files[name] = new Entry(name, dir, entry, content);
  });
  return {files};
};

module.exports = {load};
