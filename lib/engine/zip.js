// The zip container, for the JavaScript engine.
const zlib = require('zlib');
const {promisify} = require('util');

const deflateRaw = promisify(zlib.deflateRaw);

let crcTable;
// zlib.crc32 needs Node 20.15 or 22.2
const crc32 =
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

// Compress a list of buffers as one zip entry. Each buffer is compressed on its own, in the
// thread pool, and the results are joined.
const pack = async (name, buffers, level) => {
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

module.exports = {pack, build};
