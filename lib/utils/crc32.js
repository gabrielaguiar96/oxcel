/* eslint-disable no-bitwise */
const zlib = require('zlib');

let crcTable;
// zlib.crc32 needs Node 20.15 or 22.2, and a browser has none
module.exports =
  zlib.crc32 ||
  ((buffer, crc = 0) => {
    if (!crcTable) {
      crcTable = new Int32Array(256).map((_, n) => {
        for (let k = 0; k < 8; k++) n = n & 1 ? (n >>> 1) ^ 0xedb88320 : n >>> 1;
        return n;
      });
    }
    crc = ~crc;
    for (let i = 0; i < buffer.length; i++) crc = crcTable[(crc ^ buffer[i]) & 255] ^ (crc >>> 8);
    return ~crc >>> 0;
  });
