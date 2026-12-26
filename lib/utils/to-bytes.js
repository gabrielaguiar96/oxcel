// data as a Buffer without a copy, or null if it is not bytes
module.exports = data => {
  if (Buffer.isBuffer(data)) return data;
  if (data instanceof Uint8Array) return Buffer.from(data.buffer, data.byteOffset, data.length);
  if (data instanceof ArrayBuffer) return Buffer.from(data);
  return null;
};
