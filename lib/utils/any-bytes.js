// What JSZip takes as the content of a file, as a Buffer
/* global Blob, Response */
const toBytes = require('./to-bytes');

const kindOf = data => Object.prototype.toString.call(data).slice(8, -1);

// null if it is not something with bytes. A string has one in each character
const bytesOf = data => {
  if (typeof data === 'string') return Buffer.from(data, 'latin1');
  const bytes = toBytes(data);
  if (bytes) return bytes;
  switch (kindOf(data)) {
    case 'Array':
    case 'ArrayBuffer': // of another window or `vm`, that `instanceof` does not know
      return Buffer.from(data);
    case 'Uint8Array': // the same
      return Buffer.from(data.buffer, data.byteOffset, data.length);
    default:
      return null;
  }
};

const isBlob = data => typeof Blob !== 'undefined' && (data instanceof Blob || ['Blob', 'File'].includes(kindOf(data)));

const isStream = data =>
  !!data && typeof data.on === 'function' && typeof data.pause === 'function' && typeof data.resume === 'function';

// The same for what has to wait: a promise or a Blob. `name` is for the error
const readBytes = async (name, promise) => {
  let data = await promise;
  // not all browsers have the first one
  if (isBlob(data)) data = await (data.arrayBuffer ? data : new Response(data)).arrayBuffer();
  const bytes = bytesOf(data);
  if (bytes) return bytes;
  throw new Error(
    `Can't read the data of '${name}'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?`
  );
};

module.exports = {bytesOf, readBytes, isStream};
