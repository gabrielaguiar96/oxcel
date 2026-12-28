// The zip container, for the JavaScript engine.
const zlib = require('zlib');
const {promisify} = require('util');
const crc32 = require('../utils/crc32');
const {checkSizes} = require('./limits');
const {Refusal} = require('./types');
// only for a browser
const lazy = require('../utils/lazy')({flate: () => require('../utils/flate')});

// a browser has flate.js in their place
const deflateRaw = process.browser ? undefined : promisify(zlib.deflateRaw);
const inflateRaw = process.browser ? undefined : promisify(zlib.inflateRaw);

// If a part has other bytes than the ones that somebody packed. Some programs write a zero in place of the crc,
// and then nobody knows. Without the function of Node this would take too long, so there is no answer
const isChanged = (content, crc) => !!zlib.crc32 && crc !== 0 && zlib.crc32(content) !== crc;

// The crc of two pieces, one after the other, where the second has `size` bytes: `first` goes on
// for so many zeros. That is a product of polynomials over GF(2), and the powers of x are quick
const POLYNOMIAL = 0xedb88320;
const multiply = (a, b) => {
  let product = 0;
  for (let bit = 0x80000000; bit; bit >>>= 1) {
    if (a & bit) product ^= b;
    b = b & 1 ? (b >>> 1) ^ POLYNOMIAL : b >>> 1;
  }
  return product >>> 0;
};
const combine = (first, second, size) => {
  let power = 0x00800000; // x^8, a byte
  let zeros = 0x80000000; // x^0
  // not with `>>`: the size of a file can have more than 32 bits
  for (let left = size; left > 0; left = Math.floor(left / 2)) {
    if (left % 2) zeros = multiply(zeros, power);
    power = multiply(power, power);
  }
  return (multiply(zeros, first) ^ second) >>> 0;
};

// A piece of a file. All but the last end so that the next one can come after them
const packPiece = async (buffer, {isStored, zlib: options}, isLast) => ({
  crc: crc32(buffer),
  size: buffer.length,
  data: isStored
    ? buffer
    : await deflateRaw(buffer, {
        ...options,
        finishFlush: isLast ? zlib.constants.Z_FINISH : zlib.constants.Z_SYNC_FLUSH,
      }),
});

const joinPieces = pieces =>
  pieces.length === 1
    ? pieces[0]
    : pieces.reduce(
        (all, {crc, size, data}, i) => {
          all.crc = i ? combine(all.crc, crc, size) : crc;
          all.size += size;
          all.list.push(data);
          if (i === pieces.length - 1) all.data = Buffer.concat(all.list);
          return all;
        },
        {crc: 0, size: 0, list: [], data: null}
      );

// Compress a list of buffers as one zip entry. Each buffer is compressed on its own, in the
// thread pool, and the results are joined.
const pack = async (name, buffers, level) => {
  if (process.browser && level) return {name, method: 8, ...(await lazy.flate.pack(buffers, level))};
  let crc = 0;
  let size = 0;
  buffers.forEach(buffer => {
    crc = crc32(buffer, crc);
    size += buffer.length;
  });
  if (!level) {
    return {name, method: 0, crc, size, data: buffers};
  }
  const last = buffers.length - 1;
  const data = await Promise.all(
    buffers.map((buffer, i) =>
      deflateRaw(buffer, {
        level,
        finishFlush: i === last ? zlib.constants.Z_FINISH : zlib.constants.Z_SYNC_FLUSH,
      })
    )
  );
  return {name, method: 8, crc, size, data};
};

const MAX = 0xffffffff;

const build = entries => {
  const body = [];
  const directory = [];
  let offset = 0;
  entries.forEach(({name, method, crc, size, data}) => {
    const nameBytes = Buffer.from(name);
    const packed = data.reduce((sum, buffer) => sum + buffer.length, 0);

    // the fields that the local header and the directory have in common
    const common = Buffer.alloc(26);
    common.writeUInt16LE(20, 0); // version needed
    common.writeUInt16LE(nameBytes.length === name.length ? 0 : 0x800, 2); // utf8 name
    common.writeUInt16LE(method, 4);
    common.writeUInt16LE(0x21, 8); // 1980-01-01
    common.writeUInt32LE(crc, 10);
    common.writeUInt32LE(packed, 14);
    common.writeUInt32LE(size, 18);
    common.writeUInt16LE(nameBytes.length, 22);

    body.push(Buffer.from('PK\x03\x04', 'latin1'), common, nameBytes, ...data);

    const rest = Buffer.alloc(14);
    rest.writeUInt32LE(offset, 10);
    directory.push(Buffer.from('PK\x01\x02\x14\0', 'latin1'), common, rest, nameBytes);

    offset += 30 + nameBytes.length + packed;
    if (offset > MAX || size > MAX) throw new Error('The file is too big for a zip without zip64');
  });

  const directoryBytes = Buffer.concat(directory);
  const end = Buffer.alloc(22);
  end.write('PK\x05\x06', 0, 'latin1');
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directoryBytes.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...body, directoryBytes, end]);
};

// Gives the files with these names another content, in the bytes of the zip itself: a copy of a big zip
// needs a lot of memory. Only for a zip that `list` takes. False if a file has no room for `content`
const replace = (bytes, names, content) => {
  const end = bytes.lastIndexOf('PK\x05\x06', bytes.length - 22, 'latin1');
  const found = [];
  for (let p = bytes.readUInt32LE(end + 16); p < end; ) {
    const nameEnd = p + 46 + bytes.readUInt16LE(p + 28);
    if (names.has(bytes.toString('utf8', p + 46, nameEnd).replace(/^\//, ''))) found.push(p);
    p = nameEnd + bytes.readUInt16LE(p + 30) + bytes.readUInt16LE(p + 32);
  }
  if (found.some(p => bytes.readUInt32LE(p + 20) < content.length)) return false;
  const crc = crc32(content);
  found.forEach(p => {
    const local = bytes.readUInt32LE(p + 42);
    // both have the same fields, and the directory has one more before them
    [p + 8, local + 6].forEach(at => {
      // the sizes do not come after the content
      bytes.writeUInt16LE(bytes.readUInt16LE(at) & ~8, at);
      bytes.writeUInt16LE(0, at + 2);
      bytes.writeUInt32LE(crc, at + 8);
      bytes.writeUInt32LE(content.length, at + 12);
      bytes.writeUInt32LE(content.length, at + 16);
    });
    content.copy(bytes, local + 30 + bytes.readUInt16LE(local + 26) + bytes.readUInt16LE(local + 28));
  });
  return true;
};

// The files in a zip, in the order of the directory: [{name, method, crc, size, data}]
// `mayBeBig` is for who takes only some small entries. `isText` says by the name which files are read
// as one string
const list = (bytes, mayBeBig, isText = () => false) => {
  const end = bytes.length < 22 ? -1 : bytes.lastIndexOf('PK\x05\x06', bytes.length - 22, 'latin1');
  if (end < 0) throw new Refusal('not a zip');
  const count = bytes.readUInt16LE(end + 10);
  const length = bytes.readUInt32LE(end + 12);
  let p = bytes.readUInt32LE(end + 16);
  // no zip64, no parts in other disks, nothing before the first file
  if (count === 0xffff || p + length !== end || bytes.readUInt16LE(end + 8) !== count) {
    throw new Refusal('unusual zip');
  }

  if (end + 22 + bytes.readUInt16LE(end + 20) !== bytes.length) throw new Refusal('unusual end of a zip');

  const names = new Set();
  const entries = [];
  for (let i = 0; i < count; i++) {
    if (p + 46 > end || bytes.readUInt32LE(p) !== 0x02014b50) throw new Refusal('bad directory');
    const flags = bytes.readUInt16LE(p + 8);
    const method = bytes.readUInt16LE(p + 10);
    const crc = bytes.readUInt32LE(p + 16);
    const packed = bytes.readUInt32LE(p + 20);
    const size = bytes.readUInt32LE(p + 24);
    const nameLength = bytes.readUInt16LE(p + 28);
    const offset = bytes.readUInt32LE(p + 42);
    const rawName = bytes.subarray(p + 46, p + 46 + nameLength);
    const name = rawName.toString().replace(/^\//, '');
    let extra = p + 46 + nameLength;
    const extraEnd = extra + bytes.readUInt16LE(p + 30);
    if (extraEnd > end) throw new Refusal('unusual extra fields');
    while (extra + 4 <= extraEnd) {
      const next = extra + 4 + bytes.readUInt16LE(extra + 2);
      // a cut field, or another name for the file
      if (next > extraEnd || bytes.readUInt16LE(extra) === 0x7075) throw new Refusal('unusual extra fields');
      extra = next;
    }
    const isFolder = bytes[p + 38] & 0x10;
    p += 46 + nameLength + bytes.readUInt16LE(p + 30) + bytes.readUInt16LE(p + 32);

    if (flags & 1 || (method !== 0 && method !== 8) || size === MAX || packed === MAX || offset === MAX) {
      throw new Refusal(`unusual zip entry ${name}`);
    }
    // without the flag the name is not utf8
    // eslint-disable-next-line no-control-regex
    if (!(flags & 0x800) && /[^\0-\x7f]/.test(name)) throw new Refusal(`unusual name ${name}`);
    if (isFolder && !name.endsWith('/')) throw new Refusal(`unusual folder ${name}`);
    if (names.has(name) || /(^|\/)\.{0,2}\//.test(name)) throw new Refusal(`unusual name ${name}`);
    names.add(name);
    if (offset + 30 > end || bytes.readUInt32LE(offset) !== 0x04034b50) throw new Refusal('bad offset');
    if (!bytes.subarray(offset + 30, offset + 30 + bytes.readUInt16LE(offset + 26)).equals(rawName)) {
      throw new Refusal('two names for a file');
    }
    const start = offset + 30 + bytes.readUInt16LE(offset + 26) + bytes.readUInt16LE(offset + 28);
    // deflate cannot make more than 1032 bytes from one
    if (start + packed > end || (method === 0 && packed !== size) || size > packed * 1032 + 64) throw new Refusal('bad size');
    if (!name.endsWith('/')) entries.push({name, method, crc, size, data: bytes.subarray(start, start + packed)});
  }
  if (p !== end) throw new Refusal('bad directory');
  if (!mayBeBig) {
    const texts = entries.filter(({name}) => isText(name));
    checkSizes(entries.map(({size}) => size), bytes.length, texts.map(({size}) => size));
  }
  return entries;
};

// The crc of each file in a zip that `build` or the engine made: a Map of its name
const sumsOf = bytes => {
  const sums = new Map();
  const end = bytes.lastIndexOf('PK\x05\x06', bytes.length - 22, 'latin1');
  for (let p = bytes.readUInt32LE(end + 16); p < end; ) {
    const nameEnd = p + 46 + bytes.readUInt16LE(p + 28);
    sums.set(bytes.toString('utf8', p + 46, nameEnd), bytes.readUInt32LE(p + 16));
    p = nameEnd + bytes.readUInt16LE(p + 30) + bytes.readUInt16LE(p + 32);
  }
  return sums;
};

const unpack = async ({name, method, size, data}) => {
  if (method === 0) return data;
  let content;
  if (process.browser) {
    content = await lazy.flate.inflate(data, size);
    if (!content) throw new Refusal(`cannot inflate ${name}`);
    return content;
  }
  try {
    content = await inflateRaw(data, {maxOutputLength: Math.max(size, 1)});
  } catch (error) {
    throw new Refusal(`cannot inflate ${name}: ${error.message}`);
  }
  if (content.length !== size) throw new Refusal(`bad size of ${name}`);
  return content;
};

module.exports = {crc32, isChanged, combine, packPiece, joinPieces, pack, build, list, sumsOf, unpack, replace};
