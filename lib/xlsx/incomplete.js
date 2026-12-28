// What is left of a damaged .xlsx, for `allowIncomplete`. This is loaded only once the usual reader has
// given an error. It makes a file that is whole from the parts that are, and the same reader reads that one,
// so all the engines give the same workbook.
//
// Nothing is a guess: of a part that the end of the file cuts, what comes before is right. If a part has
// other bytes than the program wrote, nobody knows which ones, and all of it is lost.
const zlib = require('zlib');
const {promisify} = require('util');
const colCache = require('../utils/col-cache');
const {SaxParser} = require('../utils/sax');
const {isCut} = require('../utils/cut-zip');
const {warningOf, partsWarningOf, shorten, MAX_CELLS} = require('../utils/incomplete');
const {crc32, build} = require('../engine/zip');
const {isLimit, maxTotal, tooBig, strings: longest} = require('../engine/limits');
const {keyOf} = require('./part-names');
const {resolveTarget} = require('./targets');
const RelType = require('./rel-type');
const {xmlEncode} = require('../utils/utils');

const inflateRaw = promisify(zlib.inflateRaw);

const [FILE, FOLDER] = [0x04034b50, 0x02014b50];
const UNKNOWN = 0xffffffff;
const MAX_ENTRIES = 0xffff;
// an unpacked file of a program that stopped has this many zeros at its end, or more
const HOLE = 512;
const MAIN = 'xl/workbook.xml';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const EMPTY_SHEET =
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>';

// ---------------------------------------------------------------------------------------------
// The zip

// Gives the unpacked bytes, and how many it took. Without an end it gives what there is. All that comes out
// has a limit
const inflater = length => {
  const max = maxTotal() + length;
  let left = max;
  return async (data, isAgain) => {
  try {
    const {buffer, engine} = await inflateRaw(data, {
      finishFlush: zlib.constants.Z_SYNC_FLUSH,
      maxOutputLength: Math.max(1, Math.min(isAgain ? max : left, longest.MAX)),
      info: true,
    });
    if (!isAgain) left -= buffer.length;
    return {content: buffer, used: engine.bytesWritten};
  } catch (error) {
    if (isLimit(error)) throw tooBig(max + 1);
    return {};
  }
  };
};

const nameAt = (bytes, at, length) => bytes.toString('utf8', at, at + length).replace(/^\//, '');

// The entries that the directory has: {name, method, crc, start, packed}. Without a `start` it is lost. All
// of it is undefined if there is no directory
const fromDirectory = bytes => {
  const end = bytes.length < 22 ? -1 : bytes.lastIndexOf('PK\x05\x06', bytes.length - 22, 'latin1');
  if (end < 0 || isCut(bytes)) return undefined;
  const count = bytes.readUInt16LE(end + 10);
  const first = end - bytes.readUInt32LE(end + 12);
  // so many bytes are missing in the file, or there are more
  const shift = first - bytes.readUInt32LE(end + 16);
  if (!count || count === MAX_ENTRIES || first < 0 || bytes.readUInt32LE(first) !== FOLDER) return undefined;
  const entries = [];
  for (let i = 0, p = first; i < count; i++) {
    if (p + 46 > end || bytes.readUInt32LE(p) !== FOLDER) return undefined;
    const length = bytes.readUInt16LE(p + 28);
    const name = nameAt(bytes, p + 46, length);
    const offset = bytes.readUInt32LE(p + 42);
    const packed = bytes.readUInt32LE(p + 20);
    // the file has its name there too
    const at = [offset, offset + shift].find(
      place =>
        place >= 0 &&
        place + 30 + length <= first &&
        bytes.readUInt32LE(place) === FILE &&
        bytes.readUInt16LE(place + 26) === length &&
        nameAt(bytes, place + 30, length) === name
    );
    entries.push({
      name,
      isLocked: !!(bytes.readUInt16LE(p + 8) % 2),
      method: bytes.readUInt16LE(p + 10),
      crc: bytes.readUInt32LE(p + 16),
      ...(at !== undefined && packed !== UNKNOWN && {start: at + 30 + length + bytes.readUInt16LE(at + 28), packed}),
    });
    p += 46 + length + bytes.readUInt16LE(p + 30) + bytes.readUInt16LE(p + 32);
  }
  return entries;
};

// How long the piece is that some programs write after a file, with its crc. Undefined if it is not that
const lengthAfter = (bytes, at, crc) =>
  [12, 16, 20, 24].find(length => {
    const next = at + length;
    if (next > bytes.length) return false;
    const isEnd = next + 4 > bytes.length || [FILE, FOLDER].includes(bytes.readUInt32LE(next));
    // 16 and 24 have a mark at the start
    return isEnd && bytes.readUInt32LE(length % 8 ? at : at + 4) === crc;
  });

// The same without a directory: one file after the other, from the first one. It never looks for the start of
// a file: a workbook may have another one in it, with parts of the same names
const fromStart = async bytes => {
  const unpack = inflater(bytes.length);
  const entries = [];
  let p = 0;
  while (p + 30 <= bytes.length && bytes.readUInt32LE(p) === FILE && entries.length < MAX_ENTRIES) {
    const flags = bytes.readUInt16LE(p + 6);
    const method = bytes.readUInt16LE(p + 8);
    const length = bytes.readUInt16LE(p + 26);
    const start = p + 30 + length + bytes.readUInt16LE(p + 28);
    const packed = bytes.readUInt32LE(p + 18);
    if (!length || start > bytes.length) break;
    const entry = {name: nameAt(bytes, p + 30, length), isLocked: !!(flags % 2), method, start};
    entries.push(entry);
    // eslint-disable-next-line no-bitwise
    if (!(flags & 8) && packed !== UNKNOWN) {
      Object.assign(entry, {crc: bytes.readUInt32LE(p + 14), packed});
      p = start + packed;
    } else if (method === 8 && !entry.isLocked) {
      // only the data says where it ends
      // eslint-disable-next-line no-await-in-loop
      const {content, used} = await unpack(bytes.subarray(start));
      const crc = content && crc32(content);
      const more = content && lengthAfter(bytes, start + used, crc);
      if (more) Object.assign(entry, {crc, packed: used});
      else if (content && start + used >= bytes.length - 24) entry.packed = Infinity;
      else entry.start = undefined;
      if (!more) break;
      p = start + used + more;
    } else {
      entry.start = undefined;
      break;
    }
  }
  return entries;
};

// {parts, isCut}. A part is {name, entry, content(), isWhole}: its bytes are those of the program, or the first
// ones of them if the file ends there. Without `content` it is lost
const open = async bytes => {
  const unpack = inflater(bytes.length);
  let entries = fromDirectory(bytes);
  const hasEnd = !!entries;
  if (!entries) {
    let end = bytes.length;
    while (end && !bytes[end - 1]) end--;
    if (bytes.length - end >= HOLE) bytes = bytes.subarray(0, end);
    entries = await fromStart(bytes);
  }
  entries = entries.filter(({name}) => !name.endsWith('/'));
  const parts = new Map();
  for (const {name, isLocked, method, crc, start, packed} of entries) {
    // one of them is an old one, or a trap
    if (isLocked || parts.has(keyOf(name))) return undefined;
    const part = {name};
    parts.set(keyOf(name), part);
    const isAll = start + packed <= bytes.length;
    const data = start === undefined ? undefined : bytes.subarray(start, isAll ? start + packed : bytes.length);
    if (data && (method === 0 || method === 8)) {
      const read = async isAgain => (method ? (await unpack(data, isAgain)).content : data);
      // eslint-disable-next-line no-await-in-loop
      const content = await read();
      if (content) {
        part.isWhole = isAll && crc32(content) === crc;
        if (part.isWhole) part.entry = {name, method, crc, size: content.length, data: [data]};
        // one at a time is in memory
        if (part.isWhole || !isAll) part.content = () => read(true);
      }
    }
  }
  return {parts, isCut: !hasEnd};
};

// ---------------------------------------------------------------------------------------------
// The XML

const localOf = name => name.slice(name.indexOf(':') + 1);

// Reads the elements of `text` up to the first thing that is wrong. `onOpen` and `onClose` get the name, the
// depth (1 for the root), and the place after the tag. True if nothing is wrong
const walk = (text, onOpen, onClose) => {
  const parser = new SaxParser();
  let depth = 0;
  let failure;
  parser.on('error', error => {
    failure = error;
    throw error;
  });
  parser.on('opentag', ({name, attributes}) => onOpen(name, ++depth, parser.position, attributes));
  parser.on('closetag', ({name}) => onClose(name, depth--, parser.position));
  try {
    parser.write(text).close();
    return true;
  } catch (error) {
    if (error !== failure) throw error;
    return false;
  }
};

// The texts of the cells before the first one that is not whole: {text, count, isWhole}
const readStrings = text => {
  let root;
  let count = 0;
  let end = 0;
  const isWhole = walk(
    text,
    (name, depth) => {
      if (depth === 1) root = name;
    },
    (name, depth, place) => {
      if (depth !== 2 || localOf(name) !== 'si') return;
      count++;
      end = place;
    }
  );
  if (!root || localOf(root) !== 'sst') return {count: 0};
  if (isWhole) return {count, text, isWhole};
  return {count, text: count ? `${text.slice(0, end)}</${root}>` : undefined};
};

const isGoodXml = (text, wanted) => {
  let root;
  const isWhole = walk(
    text,
    (name, depth) => {
      if (depth === 1) root = localOf(name);
    },
    () => {}
  );
  return isWhole && root === wanted;
};

const ADDRESS = /^([A-Z]{1,3})([1-9]\d{0,6})$/;

// A sheet up to the last cell that is whole, or up to the last element after the cells. `texts` is how many
// texts there are, and `hasStyles` is false if they are lost.
// {text, lost: {count, cells, lastCell} if it lacks something, hasData}
const readSheet = (text, texts, hasStyles) => {
  const pieces = [];
  let from = 0;
  // the names of the elements that are open, and how many of them are open at `end`
  const names = [];
  let end = 0;
  let depthAtEnd = 0;
  let count = 0;
  const cells = [];
  let lastCell;
  let hasData = false;
  let inRows = false;
  let row = 0;
  let col = 0;
  let cell;
  const isWhole = walk(
    text,
    (name, depth, place, attributes) => {
      if (depth < 5) names[depth - 1] = name;
      const local = localOf(name);
      if (depth === 2) inRows = local === 'sheetData';
      if (!inRows) return;
      if (depth === 3) {
        row = +attributes.r || row + 1;
        col = 0;
      } else if (depth === 4 && local === 'c') {
        const [, letters, number] = ADDRESS.exec(attributes.r) || [];
        col = letters ? colCache.l2n(letters) : col + 1;
        row = +number || row;
        cell = {start: text.lastIndexOf('<', place - 1), place, type: attributes.t, style: +attributes.s};
      } else if (depth === 5 && cell) {
        if (local === 'v') cell.value = [text.lastIndexOf('<', place - 1), place];
        else if (local === 'f' || local === 'is') cell.hasMore = true;
      }
    },
    (name, depth, place) => {
      if (depth === 5 && cell && cell.value && cell.value.length === 2 && localOf(name) === 'v') cell.value.push(place);
      if (depth > (inRows ? 4 : 2)) return;
      if (depth === 4 && cell) {
        const {start, type, style, hasMore, value} = cell;
        lastCell = `${colCache.n2l(col)}${row}`;
        const number = value && type === 's' ? parseInt(text.slice(value[1], value[2]), 10) : 0;
        const lacksText = value && type === 's' && !(number >= 0 && number < texts);
        const lacksStyle = !hasStyles && style > 0 && !!value && (!type || type === 'n' || type === 'd');
        if (lacksText) {
          // its place and its style are still there
          const tag = text.slice(start, cell.place).replace(/\st\s*=\s*(?:"s"|'s')/, '');
          pieces.push(text.slice(from, start), tag, text.slice(cell.place, value[0]));
          [, , from] = value;
          hasData = hasData || !!hasMore;
        } else {
          hasData = hasData || !!value || !!hasMore;
        }
        if (lacksText || lacksStyle) {
          count++;
          if (cells.length < MAX_CELLS) cells.push(lastCell);
        }
        cell = undefined;
      }
      end = place;
      depthAtEnd = depth - 1;
    }
  );
  const isSheet = names.length && localOf(names[0]) === 'worksheet';
  if (!isSheet || (!isWhole && !end)) return {text: EMPTY_SHEET, lost: {count: 1, cells: []}, hasData: false};
  // the root has its end, and what comes after it is of no interest
  if (!isWhole && depthAtEnd) count++;
  if (isWhole && !count) return {text, hasData};
  const tags = names.slice(0, depthAtEnd).reverse().map(name => `</${name}>`);
  const changed = [...pieces, isWhole ? text.slice(from) : [text.slice(from, end), ...tags].join('')].join('');
  return {text: changed, lost: count ? {count, cells, lastCell} : undefined, hasData};
};

// ---------------------------------------------------------------------------------------------
// The workbook

// {name, attributes with the names without a prefix} of the elements with this name, or undefined if the text
// has something wrong
const elementsOf = (text, wanted) => {
  const list = [];
  const isWhole = walk(
    text,
    (name, depth, place, attributes) => {
      if (localOf(name) !== wanted) return;
      list.push(Object.fromEntries(Object.entries(attributes).map(([key, value]) => [localOf(key), value])));
    },
    () => {}
  );
  return isWhole ? list : undefined;
};

const isType = (type, wanted) => typeof type === 'string' && type.endsWith(`/${wanted}`);

const textOf = async part => (part && part.content ? (await part.content()).toString() : undefined);

const entryOf = (name, text) => {
  const data = Buffer.from(text);
  return {name, method: 0, crc: crc32(data), size: data.length, data: [data]};
};

// {bytes, warnings}, or undefined if nothing is wrong that this knows, or if there is no data
const repair = async bytes => {
  const file = await open(bytes);
  if (!file) return undefined;
  const {parts} = file;
  const find = name => name && parts.get(keyOf(name));
  // those of a part, if they are whole
  const relsOf = async name => {
    const part = find(name.replace(/[^/]*$/, '_rels/$&.rels'));
    const list = part && part.isWhole ? elementsOf(await textOf(part), 'Relationship') : undefined;
    return list && list.filter(({TargetMode}) => TargetMode !== 'External').map(rel => ({...rel, path: resolveTarget(name, rel.Target || '')}));
  };

  const {path: main = MAIN} = ((await relsOf('')) || []).find(({Type}) => isType(Type, 'officeDocument')) || {};
  const book = find(main);
  if (!book || !book.isWhole) return undefined;
  const sheets = elementsOf(await textOf(book), 'sheet');
  let rels = await relsOf(main);
  const hasRels = !!rels;
  if (!sheets || !sheets.length) return undefined;
  if (!rels) {
    // which sheet is which? With only one there is one answer
    const files = [...parts.values()].filter(({name}) => /^xl\/worksheets\/[^/]+$/.test(name));
    if (sheets.length > 1 || files.length !== 1) return undefined;
    rels = [{Id: sheets[0].id || 'rId1', Type: RelType.Worksheet, path: files[0].name}];
  }

  // the parts that get another content, or none
  const changed = new Map();
  const lost = [];
  if (!hasRels) {
    const name = main.replace(/[^/]*$/, '_rels/$&.rels');
    const [{Id, Type, path}] = rels;
    const attributes = [['Id', Id], ['Type', Type], ['Target', `/${path}`]].map(([key, value]) => ` ${key}="${xmlEncode(value)}"`);
    changed.set(keyOf(name), {name, text: `<Relationships xmlns="${RELATIONSHIPS}"><Relationship${attributes.join('')}/></Relationships>`});
    lost.push(name);
  }
  const lose = path => {
    changed.set(keyOf(path), undefined);
    lost.push(path);
  };
  // The end of the file may cut only what the zip has after the last byte of a text: then all of it is there
  const change = ({name, entry}, text, isWhole) => {
    if (!isWhole || !entry) changed.set(keyOf(name), {name, text});
    if (!isWhole) lost.push(name);
  };
  const pathOf = type => (rels.find(({Type}) => isType(Type, type)) || {}).path;

  let texts = 0;
  const stringsPath = pathOf('sharedStrings') || 'xl/sharedStrings.xml';
  const strings = find(stringsPath);
  if (strings && strings.content) {
    const {count, text, isWhole} = readStrings(await textOf(strings));
    texts = count;
    if (!text) lose(strings.name);
    else change(strings, text, isWhole);
  }
  // a workbook may have none, but only its rels say so
  const usualStyles = 'xl/styles.xml';
  const stylesPath = pathOf('styles') || (find(usualStyles) || !hasRels ? usualStyles : undefined);
  const styles = find(stylesPath);
  const stylesText = await textOf(styles);
  const hasStyles = !stylesPath || !!(stylesText && isGoodXml(stylesText, 'styleSheet'));
  if (styles && !hasStyles) lose(styles.name);
  else if (styles) change(styles, stylesText, true);

  const warnings = [];
  let hasData = false;
  const seen = new Set();
  const relById = new Map(rels.map(rel => [rel.Id, rel]));
  for (const {name, id} of sheets) {
    const {Type, path} = relById.get(id) || {};
    if (isType(Type, 'worksheet') && path && !seen.has(keyOf(path))) {
      seen.add(keyOf(path));
      const part = find(path);
      // eslint-disable-next-line no-await-in-loop
      const text = (await textOf(part)) || '';
      const sheet = readSheet(text, texts, hasStyles);
      const partName = (part && part.name) || path;
      hasData = hasData || sheet.hasData;
      if (sheet.text !== text || !part.entry) changed.set(keyOf(path), {name: partName, text: sheet.text});
      if (sheet.lost) warnings.push(warningOf({worksheet: name, part: partName, ...sheet.lost}));
      else if (sheet.text !== text) lost.push(partName);
    }
  }
  if (!hasData) return undefined;

  const entries = [];
  parts.forEach(({name, entry}, key) => {
    if (changed.has(key)) return;
    if (entry) entries.push(entry);
    else lost.push(name);
  });
  changed.forEach(part => part && entries.push(entryOf(part.name, part.text)));
  if (!lost.length && !warnings.length && !file.isCut) return undefined;
  if (lost.length || !warnings.length) warnings.push(partsWarningOf(lost));
  return {bytes: build(entries), warnings: shorten(warnings)};
};

// `error` is the one of the usual reader. It is the one that people know, so it stays if this does no better
const load = async (xlsx, bytes, options, error) => {
  const file = await repair(bytes).catch(other => {
    throw isLimit(other) ? other : error;
  });
  if (!file) throw error;
  try {
    // eslint-disable-next-line no-underscore-dangle
    await xlsx._loadZip(file.bytes, options);
  } catch (other) {
    throw isLimit(other) ? other : error;
  }
  xlsx.workbook.warnings = xlsx.workbook.warnings.concat(file.warnings);
  return xlsx.workbook;
};

module.exports = {load, repair};
