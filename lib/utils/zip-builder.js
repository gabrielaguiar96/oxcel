/* eslint-disable no-bitwise, no-await-in-loop */
// Makes a zip for the option `zip`, that has all the options of JSZip#generateAsync, for the original code and for
// a browser. The files, their order and the bytes around them are those of JSZip 3.10:
//   JSZip, (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso, MIT license
const crc32 = require('./crc32');
const {deflate} = require('./flate');
const {bytesOf, readBytes, isStream} = require('./any-bytes');

const METHODS = {STORE: 0, DEFLATE: 8};
// what `type` can be, and what a stream makes of it: the text of these is what gets to the file
const TYPES = {
  nodebuffer: bytes => bytes,
  uint8array: bytes => bytes,
  arraybuffer: bytes => bytes,
  array: bytes => bytes,
  blob: bytes => bytes,
  string: bytes => Buffer.from(bytes.toString('latin1')),
  base64: bytes => Buffer.from(bytes.toString('base64')),
};
const UNIX = ['darwin', 'freebsd', 'linux', 'sunos', 'UNIX'];
const MAX = 0xffffffff;
const NOTHING = Buffer.alloc(0);

const parentOf = path => {
  const at = path.lastIndexOf('/', path.length - 2);
  return at > 0 ? path.slice(0, at) : '';
};

const decodeBase64 = text => {
  if (text.startsWith('data:')) throw new Error('Invalid base64 input, it looks like a data url.');
  const clean = text.replace(/[^A-Za-z0-9+/=]/g, '');
  if (clean.length % 4) throw new Error('Invalid base64 input, bad content length.');
  return Buffer.from(clean, 'base64');
};

// The content of a stream of any kind. It starts at once, so that no error of the stream comes before
const readStream = (name, stream) =>
  new Promise((resolve, reject) => {
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk));
    stream.on('error', reject);
    let isEnded = false;
    stream.on('end', () => {
      isEnded = true;
      Promise.all(chunks.map(chunk => readBytes(name, chunk))).then(list => resolve(Buffer.concat(list)), reject);
    });
    stream.on('close', () => {
      if (!isEnded) reject(new Error(`The stream of '${name}' was closed before its end`));
    });
    stream.resume();
  });

const contentOf = async ({name, data, base64}) => {
  // as text, and not as bytes
  if (typeof data === 'string') return base64 ? decodeBase64(data) : Buffer.from(data);
  return readBytes(name, data);
};

// [[size, number]] after a signature
const record = (signature, fields) => {
  const bytes = Buffer.alloc(signature.length + fields.reduce((sum, [size]) => sum + size, 0));
  bytes.write(signature, 0, 'latin1');
  let at = signature.length;
  fields.forEach(([size, value]) => {
    if (size === 2) bytes.writeUInt16LE(value & 0xffff, at);
    else bytes.writeUInt32LE(value >>> 0, at);
    at += size;
  });
  return bytes;
};

const dateOf = date => [
  [2, (date.getUTCHours() << 11) | (date.getUTCMinutes() << 5) | (date.getUTCSeconds() >> 1)],
  [2, ((date.getUTCFullYear() - 1980) << 9) | ((date.getUTCMonth() + 1) << 5) | date.getUTCDate()],
];

class ZipBuilder {
  constructor() {
    this.files = Object.create(null);
  }

  // The last file with a name takes the place of the first. `data` is a text, anything that has bytes, a promise of
  // that, or a stream. With `isStored` it is never compressed
  file(name, data, {base64 = false, isStored = false} = {}) {
    this._addFolder(parentOf(name));
    if (isStream(data)) {
      data = readStream(name, data);
      // `generate` says it
      data.catch(() => {});
    }
    this.files[name] = {name, data, base64, isStored, date: new Date(), isEmpty: !data || data.length === 0};
  }

  _addFolder(path) {
    if (!path) return;
    const name = path.endsWith('/') ? path : `${path}/`;
    if (this.files[name]) return;
    this._addFolder(parentOf(name));
    this.files[name] = {name, dir: true, date: new Date(), isEmpty: true};
  }

  // The bytes of the zip, or of its text for a `type` that is text
  async generate(options) {
    const {type = '', compression = 'STORE', compressionOptions, platform, comment, encodeFileName} = options;
    const typeName = type.toLowerCase().replace(/^binarystring$/, 'string');
    const method = compression.toUpperCase();
    if (!typeName) throw new Error('No output type specified.');
    if (!Object.keys(TYPES).includes(typeName)) throw new Error(`${typeName} is not supported by this platform`);
    if (!Object.keys(METHODS).includes(method)) throw new Error(`${method} is not a valid compression method !`);
    const settings = {
      method: METHODS[method],
      // 0 is the default too
      level: +((compressionOptions && compressionOptions.level) || -1),
      isUnix: UNIX.includes(platform),
      isLate: !!options.streamFiles,
      isOwnName: encodeFileName !== undefined,
      encode: text => (encodeFileName ? bytesOf(encodeFileName(text) || '') : Buffer.from(text)),
    };

    const body = [];
    const directory = [];
    let offset = 0;
    const files = Object.values(this.files);
    for (const file of files) {
      const {before, data, after, inDirectory} = await this._pack(file, offset, settings);
      body.push(before, data, after);
      directory.push(inDirectory);
      offset += before.length + data.length + after.length;
      if (offset > MAX) throw new Error('The file is too big for a zip without zip64');
    }
    const directoryBytes = Buffer.concat(directory);
    const commentBytes = settings.encode(comment || '');
    const counts = [[4, 0], [2, files.length], [2, files.length]];
    const end = [...counts, [4, directoryBytes.length], [4, offset], [2, commentBytes.length]];
    return TYPES[typeName](Buffer.concat([...body, directoryBytes, record('PK\x05\x06', end), commentBytes]));
  }

  async _pack(file, offset, {method, level, isUnix, isLate, isOwnName, encode}) {
    const {name, dir, date, isEmpty} = file;
    const content = isEmpty ? NOTHING : await contentOf(file);
    const isStored = isEmpty || !method || file.isStored;
    const data = isStored ? content : await deflate(content, level);
    if (content.length > MAX) throw new Error('The file is too big for a zip without zip64');

    let nameBytes = encode(name);
    const nameLength = nameBytes.length;
    const utf8 = Buffer.from(name);
    const isUtf8 = utf8.length !== name.length;
    let extraLength = 0;
    if (isUtf8) {
      // for programs that do not know the flag
      extraLength = utf8.length + 9;
      const crc = crc32(nameBytes);
      nameBytes = Buffer.concat([nameBytes, record('up', [[2, utf8.length + 5]]), record('\x01', [[4, crc]]), utf8]);
    }

    // then the numbers come after the content
    const hasDescriptor = isLate && !dir;
    const flags = (hasDescriptor ? 8 : 0) | (isUtf8 && !isOwnName ? 0x800 : 0);
    const numbers = [[4, crc32(content)], [4, data.length], [4, content.length]];
    const fieldsWith = list => [
      [2, 10], // the version that it needs
      [2, flags],
      [2, isStored ? 0 : method],
      ...dateOf(date),
      ...list,
      [2, nameLength],
      [2, extraLength],
    ];
    const folder = dir ? 0x10 : 0;
    const unix = (dir ? 0x41fd : 0x81b4) << 16;
    const comment = encode(''); // a file has none, but `encodeFileName` may give something
    const place = [[2, comment.length], [2, 0], [2, 0], [4, isUnix ? unix | folder : folder], [4, offset]];
    const first = record('PK\x03\x04', fieldsWith(hasDescriptor ? [[4, 0], [4, 0], [4, 0]] : numbers));
    return {
      before: Buffer.concat([first, nameBytes]),
      data,
      after: hasDescriptor ? record('PK\x07\x08', numbers) : NOTHING,
      inDirectory: Buffer.concat([
        record('PK\x01\x02', [[2, isUnix ? 0x031e : 0x0014], ...fieldsWith(numbers), ...place]),
        nameBytes,
        comment,
      ]),
    };
  }
}

module.exports = ZipBuilder;
