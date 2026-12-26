// The .xls of Excel 5.0 to 2003. Only the Rust engine reads it (native/src/xls.rs), and nothing
// writes it. What `load` gives is a workbook like that of an .xlsx, so it can be saved as one.
//
// The content decides, not the name: many programs write an .xlsx and call it .xls.
const engines = require('../engine');
const {Refusal} = require('../engine/types');

// the container of the old Office files. An .xlsx with a password is also in one
const CONTAINER = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

const startsWith = (bytes, start) => start.every((byte, i) => bytes[i] === byte);

// Takes a Buffer, a Uint8Array or an ArrayBuffer. A zip starts with PK
const isXls = data => {
  const bytes = data instanceof ArrayBuffer ? new Uint8Array(data, 0, Math.min(8, data.byteLength)) : data;
  if (!bytes || !(bytes.length >= 8)) return false;
  if (startsWith(bytes, CONTAINER)) return true;
  // a record that starts a workbook, without the container: some old programs write only this
  const [low, high, size, more] = bytes;
  return low === 9 && high === 8 && (size === 8 || size === 16) && more === 0;
};

const whyNot = () => {
  if (process.browser) return 'a browser cannot read it';
  const {engine} = engines;
  return `this process uses ${engine ? 'the JavaScript engine' : 'the original ExcelJS code'} (OXCEL_ENGINE, or no binary for this system)`;
};

// `limits` is for the engine
const load = async (workbook, bytes, limits, options) => {
  const {engine} = engines;
  if (!engine || !engine.readXls) {
    throw new Error(
      `This is an old .xls file, or it has a password. Only the Rust engine of oxcel reads an .xls, and ${whyNot()}. ` +
        'Save the file as .xlsx and try again'
    );
  }
  let file;
  try {
    file = await engine.readXls(bytes, limits);
  } catch (error) {
    if (error instanceof Refusal) throw new Error(`The .xls file cannot be read: ${error.message}`);
    throw error;
  }
  return require('./workbook')(workbook, file, options);
};

module.exports = {isXls, load};
