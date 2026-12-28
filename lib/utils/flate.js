// Deflate for one file of a zip, on a server and in a browser. The zlib that a browser gets does not
// know `maxOutputLength`, and has only one thread for everything
/* eslint-disable no-bitwise */
const zlib = require('zlib');
const soon = require('./soon');

const PIECE = 1 << 16;
const LARGE = 1 << 20;

// the user can still scroll and click while a large file is on its way
const feed = async (stream, data, isDone) => {
  let at = 0;
  if (process.browser) {
    for (; at + PIECE < data.length && !isDone(); at += PIECE) {
      const piece = data.slice(at, at + PIECE);
      // eslint-disable-next-line no-await-in-loop
      await new Promise(resolve => stream.write(piece, () => soon(resolve)));
    }
  }
  if (!isDone()) stream.end(at ? data.slice(at) : data);
};

// Gives {chunks, length, error}: all that came out, also before an error. It stops after `max` bytes
const run = (stream, data, max) =>
  new Promise(resolve => {
    const chunks = [];
    let length = 0;
    let isDone = false;
    const finish = error => {
      if (isDone) return;
      isDone = true;
      // the zlib of a browser fails if somebody closes it before the end of a piece, and has nothing to let go
      if (!process.browser) stream.close();
      resolve({chunks, length, error});
    };
    stream.on('data', chunk => {
      if (isDone) return;
      chunks.push(chunk);
      length += chunk.length;
      if (length > max) finish();
    });
    stream.on('end', () => finish());
    stream.on('error', finish);
    feed(stream, data, () => isDone);
  });

// What the browser itself has for this is not in JavaScript, and works next to the page. It is not worth it for a small
// part, and has only the usual level. An old browser has none, or not for a zip
const SMALL = 1 << 14;
const nativeOf = name => {
  try {
    return process.browser ? new global[name]('deflate-raw') : undefined;
  } catch (error) {
    return undefined;
  }
};

// As `run`
const runNative = async ({readable, writable}, data, max) => {
  const chunks = [];
  let length = 0;
  const writer = writable.getWriter();
  // an error is in `read` too
  writer.write(data).catch(() => {});
  writer.close().catch(() => {});
  const reader = readable.getReader();
  try {
    for (;;) {
      // eslint-disable-next-line no-await-in-loop
      const {done, value} = await reader.read();
      if (done) return {chunks, length};
      chunks.push(Buffer.from(value.buffer, value.byteOffset, value.byteLength));
      length += value.length;
      if (length > max) {
        reader.cancel().catch(() => {});
        return {chunks, length};
      }
    }
  } catch (error) {
    return {chunks, length, error};
  }
};

const join = ({chunks, length}) => (chunks.length === 1 ? chunks[0] : Buffer.concat(chunks, length));

const deflate = async (data, level) => {
  // -1 is the usual level, that is 6
  const native = data.length > SMALL && (level === -1 || level === 6) ? nativeOf('CompressionStream') : undefined;
  if (native) {
    const packed = await runNative(native, data, Infinity);
    if (!packed.error) return join(packed);
  }
  const chunkSize = Math.min(Math.max(Math.ceil(data.length / 4), PIECE), LARGE);
  const result = await run(zlib.createDeflateRaw({level, chunkSize}), data, Infinity);
  if (result.error) throw result.error;
  return join(result);
};

// JSZip gets the content in chunks of this size, and does not know of an error: it only has no more of them
const CHUNK = 1 << 14;

// The content if it has `size` bytes, or undefined. No more memory than that, whatever comes out
const inflate = async (data, size) => {
  // deflate cannot make more than 1032 bytes from one
  if (size < 0 || size > (data.length + 1) * 1032) return undefined;
  const native = size > SMALL ? nativeOf('DecompressionStream') : undefined;
  if (native) {
    const content = await runNative(native, data, size);
    if (!content.error && content.length === size) return join(content);
    // what is wrong is for the other one to say
  }
  const chunkSize = Math.min(Math.max(size, 64), LARGE);
  const all = await run(zlib.createInflateRaw({chunkSize}), data, size);
  if (!all.error && all.length === size) return join(all);
  if (size % CHUNK) return undefined;
  // so what is wrong after the last byte of a file does no harm
  const {chunks, error} = await run(zlib.createInflateRaw({chunkSize: CHUNK}), data, size + CHUNK);
  const full = chunks.filter(({length}) => length === CHUNK);
  return error && full.length * CHUNK === size ? Buffer.concat(full) : undefined;
};

// Not more than the first 1024 bytes of the content, or undefined. The zlib of a browser has no `constants`
const startOf = async data => {
  const stream = zlib.createInflateRaw({chunkSize: 1024, finishFlush: (zlib.constants || zlib).Z_SYNC_FLUSH});
  const {chunks} = await run(stream, data.slice(0, 1024), 0);
  return chunks[0];
};

module.exports = {deflate, inflate, startOf};
