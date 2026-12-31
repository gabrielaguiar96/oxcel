// The `util` of Node for the files in dist/: only what oxcel and its streams use. The package with this name has much more
const promisify = work => (...args) =>
  new Promise((resolve, reject) => work(...args, (error, result) => (error ? reject(error) : resolve(result))));

const {TextDecoder, TextEncoder} = global;

module.exports = {promisify, TextDecoder, TextEncoder, inherits: require('inherits')};
