// A zip may have something before it, such as the program that unpacks it, and zip-reader.js takes it as it is.
// But a workbook that ends too early may have a whole zip in it: another workbook, that is a part of the
// first one and is not packed. That one must not open in its place.
const toBytes = require('./to-bytes');

const [FILE, FOLDER, END] = [0x04034b50, 0x02014b50, 0x06054b50];

const isCut = data => {
  const bytes = toBytes(data);
  if (!bytes || bytes.length < 22 || bytes.readUInt32LE(0) !== FILE) return false;
  const end = bytes.lastIndexOf('PK\x05\x06', bytes.length - 22, 'latin1');
  if (end < 0 || bytes.readUInt32LE(end) !== END) return false;
  const size = bytes.readUInt32LE(end + 12);
  const start = bytes.readUInt32LE(end + 16);
  // zip64 has the real numbers somewhere else
  if (size === 0xffffffff || start === 0xffffffff || start + size >= end) return false;
  // with wrong numbers, but of this file
  return bytes.readUInt32LE(start) !== FOLDER;
};

module.exports = {
  isCut,
  // The error of zip-reader.js for a file that ends too early
  checkEnd(data) {
    if (isCut(data)) throw new Error('Corrupted zip: the file ends too early, and what has an end is another file inside it');
  },
};
