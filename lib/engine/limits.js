// A small zip can hold a very big file. The size of what comes out of it has a limit, so that a
// bad file gives an error and does not take all the memory of the server.
const os = require('os');
const {promisify} = require('util');
const zlib = require('zlib');

const MB = 1024 * 1024;

// a longer string is not possible in Node, so ExcelJS cannot read a bigger file either
const MAX_FILE = 0x1fffffe8;

// The bytes that all the files of a zip may have. The rows of a sheet need many times the size of
// its XML in memory
const maxTotal = () => {
  const {OXCEL_MAX_UNPACKED_MB: megabytes} = process.env;
  if (megabytes > 0) return megabytes * MB;
  let memory = os.totalmem();
  // the limit of the container
  const limit = process.constrainedMemory ? process.constrainedMemory() : 0;
  if (limit > 0 && limit < memory) memory = limit;
  return Math.min(memory / 4, 1024 * MB);
};

const tooBig = total => {
  const max = Math.floor(maxTotal() / MB);
  return new Error(
    total / MB > max
      ? `The file has ${Math.ceil(total / MB)} MB when unpacked, and the limit is ${max} MB. OXCEL_MAX_UNPACKED_MB changes the limit`
      : 'The file has a part that is too big for a string'
  );
};

const checkSizes = sizes => {
  const total = sizes.reduce((sum, size) => sum + size, 0);
  if (total > maxTotal() || sizes.some(size => size > MAX_FILE)) throw tooBig(total);
};

// For an entry of JSZip. It unpacks all of a file before it looks at the size that the zip says, and
// that may be a lie. This stops at that size, with the same error
const checkInflated = async ({_data: data}) => {
  if (!data || !data.compressedContent || data.compression.magic !== '\x08\x00') return;
  try {
    await promisify(zlib.inflateRaw)(data.compressedContent, {maxOutputLength: Math.max(data.uncompressedSize, 1)});
  } catch (error) {
    if (error.code === 'ERR_BUFFER_TOO_LARGE') throw new Error('Bug : uncompressed data size mismatch');
    // JSZip has its own words for the others
  }
};

module.exports = {checkSizes, checkInflated, tooBig, maxTotal, MAX_FILE};
