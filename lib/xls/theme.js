// The themes of an .xls: that of the workbook, and those that only one chart has. Excel 2007 and later
// put each in the file as a small package, with its pictures.
const zlib = require('zlib');
const {promisify} = require('util');
const zip = require('../engine/zip');
const {SaxParser} = require('../utils/sax');
const {element} = require('./xml');
const {Package} = require('../xlsx/preserve-read');

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
// one of Excel has some thousand bytes
const MAX_THEME = 4 * 1024 * 1024;
// all those of a file, with their pictures
const MAX_THEMES = 64 * 1024 * 1024;
const MAX_MAP = 64 * 1024;

// how a zip starts
const PACKAGE = 0x04034b50;

const ACCENTS = [1, 2, 3, 4, 5, 6].map(number => `accent${number}`);
const MAP = ['bg1', 'tx1', 'bg2', 'tx2', ...ACCENTS, 'hlink', 'folHlink'];
const COLORS = new Set(['dk1', 'lt1', 'dk2', 'lt2', ...ACCENTS, 'hlink', 'folHlink']);

const PICTURE_TAG = /<(\/?)((?:[\w-]+:)?)blipFill\b[^>]*>/g;
const IMAGE = /^image\/[\w.+-]+$/i;
const inflate = promisify(zlib.inflateRaw);

// [where it is in its package, the element, what it has at least one of]
const KINDS = {
  book: [/(^|\/)theme\d*\.xml$/i, 'theme', ['clrScheme']],
  chart: [/(^|\/)theme(?:Override)?\d*\.xml$/i, 'themeOverride', ['clrScheme', 'fontScheme', 'fmtScheme']],
};

const refuse = () => {
  throw new Error('not a theme');
};

// Gives each element to `onElement`, with how deep it is. An error if it is not XML
const readXml = (text, onElement) => {
  const parser = new SaxParser({xmlns: true});
  let depth = 0;
  parser.on('error', refuse);
  parser.on('doctype', refuse);
  parser.on('opentag', tag => onElement(tag, depth++));
  parser.on('closetag', () => depth--);
  parser.write(text).close();
};

// The ids of the pictures of a theme, or an error if it is something else
const idsOf = (text, [, root, needed]) => {
  const ids = new Set();
  let isTheme = false;
  readXml(text, ({local, uri, attributes}, depth) => {
    if (!depth && (local !== root || uri !== DRAWING)) refuse();
    Object.values(attributes).forEach(one => one.uri === RELATIONSHIPS && ids.add(one.value));
    if (needed.includes(local) && uri === DRAWING) isTheme = true;
  });
  if (!isTheme) refuse();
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

// How many bytes the themes of a file may still have
const newRoom = () => ({left: MAX_THEMES});

const spend = (room, size) => {
  room.left -= size;
  if (room.left < 0) refuse();
};

// XML without a package, that may be compressed
const readPlain = async (bytes, room, most) => {
  const maxOutputLength = Math.min(most, Math.max(room.left, 1));
  const data = bytes[0] === 0x3c ? bytes : await inflate(bytes, {maxOutputLength});
  spend(room, data.length);
  return data;
};

// The parts of a package. The theme of a chart may also be there without one
const partsOf = async (bytes, room, name) => {
  if (bytes.length < 4 || bytes.readUInt32LE(0) !== PACKAGE) {
    const data = await readPlain(bytes, room, MAX_THEME);
    return {names: [name], getData: async () => data};
  }
  const entries = new Map(zip.list(bytes).map(entry => [entry.name, entry]));
  const getData = async one => {
    const entry = entries.get(one);
    spend(room, entry.size);
    const data = await zip.unpack(entry);
    if (zip.crc32(data) !== entry.crc) refuse();
    return data;
  };
  return {names: [...entries.keys()], getData, sizeOf: one => entries.get(one).size};
};

// The pictures with these ids, as rels
const picturesOf = async (name, ids, {names, getData}) => {
  const rels = new Map();
  try {
    const pack = new Package(names, getData, {media: [], mediaIndex: {}});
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
    return [];
  }
  return rels.size === ids.size ? [...rels.values()] : [];
};

// The colors of the cells use the theme of the workbook. Gives the XML and the pictures of a theme, as
// {xml, rels, isPart}. Nothing if there is none, and null if it is damaged. `room` is that of the file
const themeOf = async (bytes, room, kind = KINDS.book) => {
  if (!bytes.length) return undefined;
  try {
    const [path] = kind;
    const parts = await partsOf(bytes, room, 'theme1.xml');
    const name = parts.names.find(one => path.test(one));
    if (parts.sizeOf && parts.sizeOf(name) > MAX_THEME) return null;
    const xml = (await parts.getData(name)).toString();
    const ids = idsOf(xml, kind);
    if (!ids.size) return {xml, rels: []};
    const rels = await picturesOf(name, ids, parts);
    if (rels.length) return {xml, rels};
    // Excel repairs a file with a picture that is not there, and the colors are worth more than it
    const plain = withoutPictures(xml);
    return idsOf(plain, kind).size ? null : {xml: plain, rels: [], isPart: true};
  } catch (error) {
    return null;
  }
};

// The colors that a chart has in place of those of the theme, as an element. Nothing if they are the
// same, and null if they are damaged
const colorMapOf = async (bytes, room) => {
  try {
    const data = await readPlain(bytes, room, MAX_MAP);
    let map = null;
    readXml(data.toString(), ({local, attributes}) => {
      if (local === 'masterClrMapping') map = undefined;
      const colors = MAP.map(name => (attributes[name] || {}).value);
      if (!map && colors.every(color => COLORS.has(color))) {
        map = element('c:clrMapOvr', Object.fromEntries(MAP.map((name, i) => [name, colors[i]])));
      }
    });
    return map;
  } catch (error) {
    return null;
  }
};

module.exports = {newRoom, themeOf, chartThemeOf: (bytes, room) => themeOf(bytes, room, KINDS.chart), colorMapOf};
