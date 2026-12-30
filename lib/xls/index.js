// The .xls of Excel 5.0 to 2003. Only the Rust engine reads it (native/src/xls.rs), and nothing
// writes it. What `load` gives is a workbook like that of an .xlsx, so it can be saved as one.
//
// The content decides, not the name: many programs write an .xlsx and call it .xls.
const lazy = require('../utils/lazy')({
  engines: () => require('../engine'),
  Theme: () => require('./theme'),
  Types: () => require('../engine/types'),
});

// the container of the old Office files. An .xlsx with a password is also in one
const CONTAINER = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

const startsWith = (bytes, start) => start.every((byte, i) => bytes[i] === byte);

// Takes a Buffer, a Uint8Array or an ArrayBuffer. A zip starts with PK
const isXls = data => {
  const bytes = data instanceof ArrayBuffer ? new Uint8Array(data, 0, Math.min(8, data.byteLength)) : data;
  if (!bytes || !(bytes.length >= 8)) return false;
  if (startsWith(bytes, CONTAINER)) return true;
  // a record that starts a workbook, without the container: some old programs write only this, and so
  // does Excel 2.0 to 4.0, whose files get an error that says it
  const [low, high, size, more] = bytes;
  return low === 9 && [0, 2, 4, 8].includes(high) && [4, 6, 8, 16].includes(size) && more === 0;
};

const whyNot = () => {
  if (process.browser) return 'a browser cannot read it';
  const {engine} = lazy.engines;
  return `this process uses ${engine ? 'the JavaScript engine' : 'the original ExcelJS code'} (OXCEL_ENGINE, or no binary for this system)`;
};

// What the engine makes of a file, or an error that says why it cannot
const ask = async (bytes, question) => {
  const {engine} = lazy.engines;
  if (!engine || !engine.readXls) {
    const error = new Error(
      `This is an old .xls file, or it has a password. Only the Rust engine of oxcel reads an .xls, and ${whyNot()}. ` +
        'Save the file as .xlsx and try again'
    );
    // the name of the stream where an .xlsx is once it is encrypted
    if (bytes.includes(Buffer.from('EncryptedPackage', 'utf16le'))) error.code = 'OXCEL_PASSWORD';
    throw error;
  }
  try {
    return await question(engine);
  } catch (error) {
    if (error instanceof lazy.Types.Refusal) throw new Error(`The .xls file cannot be read: ${error.message}`);
    if (error.message.startsWith('The file has a password')) error.code = 'OXCEL_PASSWORD';
    throw error;
  }
};

const DAMAGED = 'The .xls file is damaged or incomplete';

// What `read(false)` gives, or what `read(true)` does if the file is damaged and the user wants what is
// left of it. If nothing is, the error is the first one
const readLeft = async (read, {allowIncomplete} = {}, hasData = () => true) => {
  try {
    return await read(false);
  } catch (error) {
    if (allowIncomplete !== true || !error.message.startsWith(DAMAGED)) throw error;
    const left = await read(true).catch(other => {
      // it needs too much memory, for example
      throw other.message.startsWith(DAMAGED) ? error : other;
    });
    if (!hasData(left)) throw error;
    // the name of the stream
    left.part = (error.part || 'Workbook').replace(/\/.*$/s, '');
    return left;
  }
};

const hasCells = ({sheets}) => sheets.some(({cells}) => cells.types.some(type => type !== lazy.Types.EMPTY));

// `limits` is for the engine
const load = async (workbook, bytes, limits, options) => {
  const {onlyCells} = options || {};
  const read = mayLack => ask(bytes, engine => engine.readXls(bytes, limits, mayLack, onlyCells));
  const file = await readLeft(read, options || {}, hasCells);
  const room = lazy.Theme.newRoom();
  file.theme = await lazy.Theme.themeOf(file.theme, room);
  await require('./chart').readThemes(file.sheets, room);
  return require('./workbook')(workbook, file, options);
};

// {sheets: [{index, name, state, kind}], hasMacros}, without the cells. `index` is for the engine, and
// `kind` is 0 for a worksheet, 1 for macros, 2 for a chart and 3 for a dialog
const sheetsOf = (bytes, options) =>
  readLeft(mayLack => ask(bytes, engine => engine.xlsSheets(bytes, mayLack)), options);

module.exports = {isXls, load, sheetsOf};
