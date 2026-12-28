// The `util` of Node for the files in dist/: only what oxcel and its streams use. The one of browserify has much more
const promisify = work => (...args) =>
  new Promise((resolve, reject) => work(...args, (error, result) => (error ? reject(error) : resolve(result))));

const {TextDecoder, TextEncoder} = global;

module.exports = {promisify, TextDecoder, TextEncoder, inherits: require('inherits')}; // eslint-disable-line node/no-extraneous-require,import/no-extraneous-dependencies
