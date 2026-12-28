// Encrypts the stream of a workbook as Excel does, only for the tests. OpenSSL may not have RC4, so it
// is here, and all the hashes are of Node
/* eslint-disable no-bitwise */
const crypto = require('crypto');
const {u8, u16, u32, cat, record} = require('./xls-file');

const hash = (kind, ...parts) => crypto.createHash(kind).update(cat(...parts)).digest();

const rc4 = key => {
  const state = Array.from({length: 256}, (_, i) => i);
  const swap = (a, b) => {
    [state[a], state[b]] = [state[b], state[a]];
  };
  let [i, j] = [0, 0];
  for (; i < 256; i++) {
    j = (j + state[i] + key[i % key.length]) & 255;
    swap(i, j);
  }
  [i, j] = [0, 0];
  return bytes =>
    Buffer.from(bytes).map(byte => {
      i = (i + 1) & 255;
      j = (j + state[i]) & 255;
      swap(i, j);
      return byte ^ state[(state[i] + state[j]) & 255];
    });
};

const SALT = Buffer.from('000102030405060708090a0b0c0d0e0f', 'hex');
const CHECK = Buffer.from('f0f1f2f3f4f5f6f7f8f9fafbfcfdfeff', 'hex');

// each gives {pass: what FILEPASS says, block: the cipher of a part}
const old = password => {
  const start = hash('md5', Buffer.from(password, 'utf16le')).subarray(0, 5);
  const all = hash('md5', ...Array(16).fill(cat(start, SALT))).subarray(0, 5);
  const block = number => rc4(hash('md5', all, u32(number)));
  return {pass: cat(u16(1, 1, 1), SALT, block(0)(cat(CHECK, hash('md5', CHECK)))), block};
};

const newer = (password, bits, flags = 12) => {
  const start = hash('sha1', SALT, Buffer.from(password, 'utf16le'));
  const block = number => {
    const key = hash('sha1', start, u32(number)).subarray(0, bits / 8);
    return rc4(bits === 40 ? cat(key, Buffer.alloc(11)) : key);
  };
  const name = Buffer.from('Microsoft Base Cryptographic Provider v1.0\0', 'utf16le');
  const head = cat(u32(flags, 0, 0x6801, 0x8004, bits, 1, 0, 0), name);
  const check = block(0)(cat(CHECK, hash('sha1', CHECK)));
  const verifier = cat(u32(16), SALT, check.subarray(0, 16), u32(20), check.subarray(16));
  return {pass: cat(u16(1, 2, 2), u32(flags, head.length), head, verifier), block};
};

// `place` is that of the byte in the stream, and `size` that of its record
const PAD = [0xbb];
const rotate = (byte, by) => ((byte << by) | (byte >> (8 - by))) & 255;
const xor = (password, key, check, isOld) => {
  const list = [...Buffer.from(password), ...PAD].map((byte, i) => rotate(byte ^ (i & 1 ? key >> 8 : key & 255), 2));
  return {
    pass: isOld ? u16(key, check) : u16(0, key, check),
    one: (byte, place, size) => rotate(byte ^ list[(place + size) & 15], 5),
  };
};

const PASSWORD = 'VelvetSweatshop';
const WAYS = {
  'xor of Excel 95': () => xor(PASSWORD, 0xb359, 0x9a0a, true),
  xor: () => xor(PASSWORD, 0xb359, 0x9a0a),
  'rc4 of 40 bits': () => old(PASSWORD),
  'the newer rc4 of 40 bits': () => newer(PASSWORD, 40),
  'the newer rc4 of 128 bits': () => newer(PASSWORD, 128),
  'another password': () => old('another'),
  'another password, newer': () => newer('another', 128),
};

// what everybody may read, as MS-XLS 2.2.10 says
const CLEAR = [0x809, 0x2f, 0x194, 0x195, 0x196, 0xe1, 0x138];

const encrypt = (stream, {pass, block, one}) => {
  const first = 4 + stream.readUInt16LE(2);
  const more = record(0x2f, pass);
  const all = cat(stream.subarray(0, first), more, stream.subarray(first));
  let cipher;
  for (let at = 0; at + 4 <= all.length; ) {
    const kind = all.readUInt16LE(at);
    const size = all.readUInt16LE(at + 2);
    const from = at + 4;
    const end = Math.min(from + size, all.length);
    if (kind === 0x85) all.writeUInt32LE(all.readUInt32LE(from) + more.length, from);
    const start = kind === 0x85 ? from + 4 : from;
    for (let i = at; i < end; i++) {
      const isClear = i < start || CLEAR.includes(kind);
      if (one) {
        if (!isClear) all[i] = one(all[i], i, size);
      } else {
        if (i % 1024 === 0) cipher = block(i / 1024);
        const [byte] = cipher([all[i]]);
        if (!isClear) all[i] = byte;
      }
    }
    at = end;
  }
  return all;
};

// The stream `encryption`: `streams` is {name: bytes}
const together = (streams, {block}) => {
  const parts = [];
  const list = [u32(Object.keys(streams).length)];
  let at = 8;
  Object.entries(streams).forEach(([name, bytes], i) => {
    parts.push(block(i)(bytes));
    list.push(u32(at, bytes.length), u16(i), u8(name.length, 1), u32(0), Buffer.from(`${name}\0`, 'utf16le'));
    at += bytes.length;
  });
  const end = block(0)(cat(...list));
  return cat(u32(at, end.length), ...parts, end);
};

module.exports = {WAYS, PASSWORD, newer, encrypt, together};
