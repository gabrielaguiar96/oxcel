// The `zlib` of Node for the files in dist/: only the two streams that lib/utils/flate.js needs, for a browser that has
// no CompressionStream and for the levels that it does not have. The one of browserify is much bigger
/* eslint-disable node/no-extraneous-require,import/no-extraneous-dependencies,import/no-unresolved */
const deflate = require('pako/lib/zlib/deflate');
const inflate = require('pako/lib/zlib/inflate');
const messages = require('pako/lib/zlib/messages');
const ZStream = require('pako/lib/zlib/zstream');
const {Transform} = require('./browser-stream');

const Z_NO_FLUSH = 0;
const Z_SYNC_FLUSH = 2;
const Z_FINISH = 4;
const Z_STREAM_END = 1;
const Z_BUF_ERROR = -5;
const Z_DEFLATED = 8;
const WINDOW = -15; // without a header
const MEMORY = 8;

class Flate extends Transform {
  constructor(work, {chunkSize = 1 << 14, finishFlush = Z_FINISH}) {
    super();
    this.work = work;
    this.finishFlush = finishFlush;
    this.chunkSize = chunkSize;
    this.zlib = Object.assign(new ZStream(), {next_out: 0, avail_out: 0});
  }

  // all that `bytes` gives
  _run(bytes, flush) {
    const {zlib, chunkSize} = this;
    zlib.input = bytes;
    zlib.next_in = 0;
    zlib.avail_in = bytes.length;
    do {
      if (!zlib.avail_out) {
        zlib.output = Buffer.allocUnsafe(chunkSize);
        zlib.next_out = 0;
        zlib.avail_out = chunkSize;
      }
      const from = zlib.next_out;
      const status = this.work(zlib, flush);
      if (zlib.next_out > from) this.push(zlib.output.slice(from, zlib.next_out));
      this.isEnd = status === Z_STREAM_END;
      const isShort = flush === Z_FINISH && status === Z_BUF_ERROR && zlib.avail_out > 0;
      if (isShort || (status < 0 && status !== Z_BUF_ERROR) || status === 2) {
        return new Error(isShort ? 'unexpected end of file' : zlib.msg || messages[status]);
      }
    } while (!this.isEnd && !zlib.avail_out);
    if (flush === Z_FINISH && !this.isEnd) return new Error('unexpected end of file');
    return null;
  }

  _transform(bytes, encoding, done) {
    done(this.isEnd ? null : this._run(bytes, Z_NO_FLUSH));
  }

  _flush(done) {
    done(this.isEnd ? null : this._run(Buffer.alloc(0), this.finishFlush));
  }
}

const createDeflateRaw = ({level = -1, ...options} = {}) => {
  const stream = new Flate(deflate.deflate, options);
  deflate.deflateInit2(stream.zlib, level, Z_DEFLATED, WINDOW, MEMORY, 0);
  return stream;
};

const createInflateRaw = (options = {}) => {
  const stream = new Flate(inflate.inflate, options);
  inflate.inflateInit2(stream.zlib, WINDOW);
  return stream;
};

module.exports = {createDeflateRaw, createInflateRaw, constants: {Z_SYNC_FLUSH, Z_FINISH}};
