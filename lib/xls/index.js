// The .xls of Excel 5.0 to 2003. Only the Rust engine reads it (native/src/xls.rs), and nothing
// writes it. What `load` gives is a workbook like that of an .xlsx, so it can be saved as one.
//
// The content decides, not the name: many programs write an .xlsx and call it .xls.
const lazy = require('../utils/lazy')({
  Sax: () => require('../utils/sax'),
  engines: () => require('../engine'),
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

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
// one of Excel has some thousand bytes
const MAX_THEME = 4 * 1024 * 1024;

// A theme with its colors, and without pictures: those would need parts of their own
const isTheme = text => {
  const parser = new lazy.Sax.SaxParser({xmlns: true});
  const refuse = () => {
    throw new Error('not a theme');
  };
  let depth = 0;
  let hasColors = false;
  parser.on('error', refuse);
  parser.on('doctype', refuse);
  parser.on('opentag', ({local, uri, attributes}) => {
    if (!depth && (local !== 'theme' || uri !== DRAWING)) refuse();
    if (Object.values(attributes).some(one => one.uri === RELATIONSHIPS)) refuse();
    if (local === 'clrScheme' && uri === DRAWING) hasColors = true;
    depth++;
  });
  parser.on('closetag', () => depth--);
  parser.write(text).close();
  return hasColors;
};

// Excel 2007 puts its theme in the file as a small package. The colors of the cells use it. Nothing
// if there is none, and null if it is damaged
const themeOf = async bytes => {
  if (!bytes.length) return undefined;
  const zip = require('../engine/zip');
  try {
    const entry = zip.list(bytes).find(({name}) => /(^|\/)theme\d*\.xml$/i.test(name));
    if (entry.size > MAX_THEME) return null;
    const data = await zip.unpack(entry);
    if (zip.crc32(data) !== entry.crc) return null;
    const text = data.toString();
    return isTheme(text) ? text : null;
  } catch (error) {
    return null;
  }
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
  const read = mayLack => ask(bytes, engine => engine.readXls(bytes, limits, mayLack));
  const file = await readLeft(read, options || {}, hasCells);
  file.theme = await themeOf(file.theme);
  return require('./workbook')(workbook, file, options);
};

// {sheets: [{index, name, state, kind}], hasMacros}, without the cells. `index` is for the engine, and
// `kind` is 0 for a worksheet, 1 for macros, 2 for a chart and 3 for a dialog
const sheetsOf = (bytes, options) =>
  readLeft(mayLack => ask(bytes, engine => engine.xlsSheets(bytes, mayLack)), options);

module.exports = {isXls, load, sheetsOf};
