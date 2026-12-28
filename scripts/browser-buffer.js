// The `buffer` of Node for the files in dist/. The one of browserify goes through a text or its bytes one by one in
// JavaScript. A browser has faster ways, and the JavaScript engine (lib/engine) needs two methods that only Node has
const buffer = require('buffer/'); // eslint-disable-line node/no-extraneous-require,import/no-extraneous-dependencies

const {Buffer: Bytes} = buffer;
const {prototype} = Bytes;

// shorter than this, a loop is faster than the browser
const SHORT = 24;

const isUtf8 = encoding => encoding === undefined || encoding === 'utf8' || encoding === 'utf-8';

const latin1 = (bytes, from, to) => {
  let text = '';
  for (let i = from; i < to; i++) text += String.fromCharCode(bytes[i]);
  return text;
};

prototype.latin1Slice = function(from = 0, to = this.length) {
  to = Math.min(to, this.length);
  if (to - from < 4096) return latin1(this, from, to);
  return toString.call(this, 'latin1', from, to);
};

const {toString, indexOf} = prototype;
const {from: fromAny} = Bytes;

if (global.TextDecoder && global.TextEncoder) {
  const decoder = new global.TextDecoder('utf-8', {ignoreBOM: true});
  const encoder = new global.TextEncoder();

  prototype.utf8Slice = function(from = 0, to = this.length) {
    to = Math.min(to, this.length);
    if (to - from < SHORT) {
      let i = from;
      while (i < to && this[i] < 128) i++;
      if (i >= to) return latin1(this, from, to);
    }
    return decoder.decode(this.subarray(from, to));
  };

  prototype.toString = function(encoding, from, to) {
    if (!isUtf8(encoding)) return toString.call(this, encoding, from, to);
    from = Math.max(from || 0, 0);
    to = to === undefined ? this.length : Math.min(to, this.length);
    return to > from ? this.utf8Slice(from, to) : '';
  };

  Bytes.from = (value, encoding, length) => {
    if (typeof value !== 'string' || !isUtf8(encoding)) return fromAny(value, encoding, length);
    const bytes = encoder.encode(value);
    return fromAny(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  };
}

// A browser finds one byte much faster than the loop finds a text. The rows of a sheet have almost no `h` and `i`, and
// most texts to find in them do
prototype.indexOf = function(value, from, encoding) {
  if (typeof value !== 'string' || encoding !== 'latin1' || value.length < 2 || !(from >= 0)) {
    return indexOf.call(this, value, from, encoding);
  }
  const {length} = value;
  const skip = Math.max(value.search(/[hi]/), 0);
  const letter = value.charCodeAt(skip);
  for (let at = from; ; at++) {
    at = Uint8Array.prototype.indexOf.call(this, letter, at + skip) - skip;
    if (at < from || at + length > this.length) return -1;
    let i = 0;
    while (i < length && this[at + i] === value.charCodeAt(i)) i++;
    if (i === length) return at;
  }
};

module.exports = buffer;
