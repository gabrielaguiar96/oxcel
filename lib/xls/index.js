// The .xls of Excel 5.0 to 2003. Only the Rust engine reads it (native/src/xls.rs), and nothing
// writes it. What `load` gives is a workbook like that of an .xlsx, so it can be saved as one.
//
// The content decides, not the name: many programs write an .xlsx and call it .xls.
const lazy = require('../utils/lazy')({
  Saxes: () => require('saxes'),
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
  // a record that starts a workbook, without the container: some old programs write only this
  const [low, high, size, more] = bytes;
  return low === 9 && high === 8 && (size === 8 || size === 16) && more === 0;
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
// it and its pictures together
const MAX_THEME_PARTS = 64 * 1024 * 1024;

const PICTURE_TAG = /<(\/?)((?:[\w-]+:)?)blipFill\b[^>]*>/g;
const IMAGE = /^image\/[\w.+-]+$/i;

// The ids of the pictures of a theme with its colors, or an error if it is something else
const idsOf = text => {
  const parser = new lazy.Saxes.SaxesParser({xmlns: true});
  const refuse = () => {
    throw new Error('not a theme');
  };
  const ids = new Set();
  let depth = 0;
  let hasColors = false;
  parser.on('error', refuse);
  parser.on('doctype', refuse);
  parser.on('opentag', ({local, uri, attributes}) => {
    if (!depth && (local !== 'theme' || uri !== DRAWING)) refuse();
    Object.values(attributes).forEach(one => one.uri === RELATIONSHIPS && ids.add(one.value));
    if (local === 'clrScheme' && uri === DRAWING) hasColors = true;
    depth++;
  });
  parser.on('closetag', () => depth--);
  parser.write(text).close();
  if (!hasColors) refuse();
  return ids;
};

// The same theme, with the color of each look in place of its picture
const withoutPictures = xml => {
  const kept = [];
  let from = 0;
  let depth = 0;
  for (const {0: tag, 1: isEnd, 2: prefix, index} of xml.matchAll(PICTURE_TAG)) {
    if (isEnd) depth--;
    else if (!depth) kept.push(xml.slice(from, index));
    if (!isEnd && !tag.endsWith('/>')) depth++;
    if (!depth) {
      kept.push(`<${prefix}solidFill><${prefix}schemeClr val="phClr"/></${prefix}solidFill>`);
      from = index + tag.length;
    }
  }
  return kept.join('') + xml.slice(from);
};

// Excel 2007 puts its theme in the file as a small package. The colors of the cells use it. Gives its
// XML and its pictures, as {xml, rels, isPart}. Nothing if there is none, and null if it is damaged
const themeOf = async bytes => {
  if (!bytes.length) return undefined;
  const zip = require('../engine/zip');
  try {
    const entries = new Map(zip.list(bytes).map(entry => [entry.name, entry]));
    let left = MAX_THEME_PARTS;
    const getData = async name => {
      const entry = entries.get(name);
      left -= entry.size;
      if (left < 0) throw new Error('too big');
      const data = await zip.unpack(entry);
      if (zip.crc32(data) !== entry.crc) throw new Error('damaged');
      return data;
    };
    const name = [...entries.keys()].find(one => /(^|\/)theme\d*\.xml$/i.test(one));
    if (entries.get(name).size > MAX_THEME) return null;
    const xml = (await getData(name)).toString();
    const ids = idsOf(xml);
    if (!ids.size) return {xml, rels: []};
    const rels = new Map();
    try {
      const {Package} = require('../xlsx/preserve-read');
      const pack = new Package([...entries.keys()], getData, {media: [], mediaIndex: {}});
      for (const rel of (await pack.relsOf(name)) || []) {
        // eslint-disable-next-line no-await-in-loop
        const found = ids.has(rel.Id) && (await pack.follow(name, rel, 'other'));
        // it is only a picture, and in the new file it is with the others
        if (found && found.part && IMAGE.test(found.part.contentType) && !found.part.rels.length) {
          const [file] = /[^/]*$/.exec(found.part.name);
          rels.set(rel.Id, {...found, part: {...found.part, name: `xl/media/${file}`}});
        }
      }
    } catch (error) {
      rels.clear();
    }
    if (rels.size === ids.size) return {xml, rels: [...rels.values()]};
    // Excel repairs a file with a picture that is not there, and the colors are worth more than it
    const plain = withoutPictures(xml);
    return idsOf(plain).size ? null : {xml: plain, rels: [], isPart: true};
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

// `limits` is for the engine
const load = async (workbook, bytes, limits, options) => {
  const file = await ask(bytes, engine => engine.readXls(bytes, limits));
  file.theme = await themeOf(file.theme);
  return require('./workbook')(workbook, file, options);
};

// {sheets: [{index, name, state, kind}], hasMacros}, without the cells. `index` is for the engine, and
// `kind` is 0 for a worksheet, 1 for macros, 2 for a chart and 3 for a dialog
const sheetsOf = bytes => ask(bytes, engine => engine.xlsSheets(bytes));

module.exports = {isXls, load, sheetsOf};
