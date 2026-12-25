const crypto = require('crypto');

// a random id: 01234567-89ab-4cde-8f01-23456789abcd
module.exports = () => {
  const bytes = crypto.randomBytes(16);
  /* eslint-disable no-bitwise */
  bytes[6] = (bytes[6] & 0x0f) | 0x40;
  bytes[8] = (bytes[8] & 0x3f) | 0x80;
  return bytes.toString('hex').replace(/^(.{8})(.{4})(.{4})(.{4})/, '$1-$2-$3-$4-');
};
