// Zips made by hand, also those that no program should write
const zlib = require('zlib');
const crc32 = require('../../lib/utils/crc32');

const fields = list => {
  const bytes = Buffer.alloc(list.reduce((sum, [size]) => sum + size, 0));
  let at = 0;
  list.forEach(([size, value]) => {
    if (size === 8) bytes.writeBigUInt64LE(BigInt(value), at);
    else bytes.writeUIntLE(value, at, size);
    at += size;
  });
  return bytes;
};
const extraField = (id, bytes) => Buffer.concat([fields([[2, id], [2, bytes.length]]), bytes]);
// the name in UTF-8, for a file whose name is in another encoding
const unicodePath = (raw, name) => extraField(0x7075, Buffer.concat([fields([[1, 1], [4, crc32(raw)]]), Buffer.from(name)]));

// `files`: [{name, data, ...}], where the other fields replace what the directory or the local header says.
// `options`: before, after and between (bytes), comment, big (zip64), end (changes of the last record)
const rawZip = (files, {before = '', after = '', between = '', comment = '', big = false, end = {}} = {}) => {
  const body = [];
  const directory = [];
  let offset = 0;
  files.forEach(file => {
    const name = Buffer.isBuffer(file.name) ? file.name : Buffer.from(file.name);
    const localName = file.localName === undefined ? name : Buffer.from(file.localName);
    const data = Buffer.from(file.data || '');
    const {method = 8, flags = 0x800, crc = crc32(data), size = data.length, extra = Buffer.alloc(0)} = file;
    const {attributes = 0, madeBy = 20, localExtra = Buffer.alloc(0), isLate = false} = file;
    const content = file.content || (method === 8 ? zlib.deflateRawSync(data) : data);
    const {packed = content.length, place = offset} = file;
    const isBig = big || file.big;
    const allFlags = isLate ? flags | 8 : flags;
    const local = Buffer.concat([
      Buffer.from('PK\x03\x04'),
      fields([[2, 20], [2, allFlags], [2, method], [4, 0x21 << 16], [4, isLate ? 0 : crc], [4, isLate ? 0 : packed], [4, isLate ? 0 : size], [2, localName.length], [2, localExtra.length]]),
      localName,
      localExtra,
      content,
      isLate ? Buffer.concat([Buffer.from('PK\x07\x08'), fields([[4, crc], [4, packed], [4, size]])]) : Buffer.alloc(0),
    ]);
    const all = isBig ? Buffer.concat([extraField(1, fields([[8, size], [8, packed], [8, place]])), extra]) : extra;
    const fit = value => (isBig ? 0xffffffff : value);
    const about = Buffer.from(file.comment || '');
    directory.push(
      Buffer.from('PK\x01\x02'),
      fields([[2, madeBy], [2, 20], [2, allFlags], [2, method], [4, 0x21 << 16], [4, crc], [4, fit(packed)], [4, fit(size)], [2, name.length], [2, all.length], [2, about.length], [2, 0], [2, 0], [4, attributes], [4, fit(place)]]),
      name,
      all,
      about
    );
    body.push(local);
    offset += local.length;
  });
  const middle = Buffer.from(between);
  offset += middle.length;
  const list = Buffer.concat(directory);
  const count = files.length;
  const bigEnd = big
    ? Buffer.concat([
        Buffer.from('PK\x06\x06'),
        fields([[8, 44], [2, 45], [2, 45], [4, 0], [4, 0], [8, count], [8, count], [8, list.length], [8, offset]]),
        Buffer.from('PK\x06\x07'),
        fields([[4, 0], [8, offset + list.length], [4, end.disks || 1]]),
      ])
    : Buffer.alloc(0);
  const text = Buffer.from(comment);
  const last = {count, size: list.length, offset, ...end};
  return Buffer.concat([
    Buffer.from(before),
    ...body,
    middle,
    list,
    bigEnd,
    Buffer.from('PK\x05\x06'),
    fields([[2, 0], [2, 0], [2, big ? 0xffff : last.count], [2, big ? 0xffff : last.count], [4, big ? 0xffffffff : last.size], [4, big ? 0xffffffff : last.offset], [2, text.length]]),
    text,
    Buffer.from(after),
  ]);
};

module.exports = {rawZip, extraField, unicodePath, fields};
