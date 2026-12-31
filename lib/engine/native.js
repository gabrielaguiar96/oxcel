// The Rust engine. native/src/lib.rs is the other side of this file.
const {createRequire} = require('module');
const fs = require('fs');
const path = require('path');
const {tooBig, over, maxTotal, strings: limit} = require('./limits');
const platform = require('./platform');
const {withoutRepeats, isWellFormed} = require('./texts');
const {Refusal} = require('./types');

// Not a plain `require`: webpack and others would try to read the binaries of all the systems.
// So a server that is bundled into one file must say where the binary is, or have it in node_modules
const load = () => {
  const {OXCEL_BINARY: binary} = process.env;
  const requireBinary = createRequire(__filename);
  if (binary) return requireBinary(path.resolve(binary));
  // only the repository has this one. npm installs a package with the binary for the system
  const built = path.join(__dirname, `../../native/oxcel.${platform()}.node`);
  return requireBinary(fs.existsSync(built) ? built : `oxcel-${platform()}`);
};

// pieces that may wait for a thread
const MANY = 8;

// What a process with a limit may ask the system for, more than what it may use. The stacks of the
// threads and what V8 keeps for later need it
const RESERVE = 128 * 1024 * 1024;

const REFUSED = 'REFUSED ';
const TOO_BIG = 'TOO BIG ';
const OVER = 'OVER ';
const DAMAGED = 'DAMAGED ';

const call = async (promise, filled) => {
  try {
    return await promise;
  } catch (error) {
    if (error.message.startsWith(REFUSED)) throw new Refusal(error.message.slice(REFUSED.length));
    if (error.message.startsWith(TOO_BIG)) throw tooBig(+error.message.slice(TOO_BIG.length));
    if (error.message.startsWith(OVER)) throw over(error.message.slice(OVER.length), filled);
    if (error.message.startsWith(DAMAGED)) {
      const [message, part] = JSON.parse(error.message.slice(DAMAGED.length));
      throw Object.assign(new Error(message), part !== undefined && {part});
    }
    throw new Error(error.message);
  }
};

const limitsOf = ({maxRows, maxCols, filled}) => ({
  maxRows: maxRows || 0,
  maxCols: maxCols || 0,
  maxTotal: maxTotal(),
  maxFile: limit.MAX,
  filled: filled && {rows: filled.maxRows || 0, cols: filled.maxCols || 0, cells: filled.maxCells || 0},
});

// strings that came as one
class Texts {
  constructor({text, ends}) {
    this.text = text;
    this.ends = ends;
    this.length = ends.length;
  }

  get(i) {
    return this.text.slice(i ? this.ends[i - 1] : 0, this.ends[i]);
  }
}

// strings that are too long for one, so they came as some
class ManyTexts {
  constructor({text, more, ends}) {
    this.text = [text, ...more];
    this.ends = ends;
    this.length = ends.length;
  }

  get(i) {
    let from = i ? this.ends[i - 1] : 0;
    let to = this.ends[i];
    let piece = 0;
    while (to > this.text[piece].length) {
      from -= this.text[piece].length;
      to -= this.text[piece++].length;
    }
    return this.text[piece].slice(from, to);
  }
}

// `more` is a field of its own: a server can have the binary of an older version, without it
const textsOf = texts => (texts.more ? new ManyTexts(texts) : new Texts(texts));

const NONE = new Uint32Array(0);
const NO_TEXTS = new Texts({text: '', ends: NONE});
const NO_SHARES = {data: NONE, names: []};
const NO_LIST = {text: '', lengths: NONE};
const NO_ATTRIBUTES = {rows: NONE, texts: NO_TEXTS};

// Some texts, and which ones of the list these are. An older binary gives an array of objects. To make them here takes
// much less time than in the engine
const placedOf = placed => {
  if (!placed || Array.isArray(placed)) return placed || [];
  const texts = textsOf(placed.texts);
  return Array.from(placed.places, (index, i) => ({index, text: texts.get(i)}));
};

const listOf = xml => {
  if (!xml || Array.isArray(xml)) return xml || [];
  const texts = textsOf(xml);
  return Array.from({length: texts.length}, (_, i) => texts.get(i));
};

const unpackStrings = file => {
  if (!file.strings) return;
  file.strings = textsOf(file.strings);
  file.xml = placedOf(file.xml);
};

// the engine leaves out what a sheet does not have
const unpack = sheet => {
  sheet.strings = sheet.strings ? textsOf(sheet.strings) : NO_TEXTS;
  sheet.formulas = sheet.formulas ? textsOf(sheet.formulas) : NO_TEXTS;
  if (!sheet.shares) sheet.shares = NO_SHARES;
  sheet.xml = listOf(sheet.xml);
  const {attributes} = sheet;
  if (!attributes) sheet.attributes = NO_ATTRIBUTES;
  // from an older binary
  else if (Array.isArray(attributes)) sheet.attributes = {rows: attributes.map(({row}) => row), texts: {get: i => attributes[i].text}};
  else sheet.attributes = {rows: attributes.places, texts: textsOf(attributes.texts)};
};

// Strings to go as one, or as some if that is too long. The character after each string keeps the
// surrogates of two strings apart. The engine looks at the whole text for characters that XML does not
// take, so it must not be one of them
const joinSome = list => {
  if (!list.length) return '';
  // an empty string at the end gives the last character. To add it to the text would copy all of it
  list.push('');
  try {
    return list.join(' ');
  } finally {
    list.pop();
  }
};
const joinPieces = list => {
  const pieces = [];
  let size = 0;
  let from = 0;
  list.forEach((text, i) => {
    // null for rich text
    const length = text ? text.length : 0;
    size += length + 1;
    if (size > limit.MAX && i > from) {
      pieces.push(joinSome(list.slice(from, i)));
      from = i;
      size = length + 1;
    }
  });
  pieces.push(joinSome(from ? list.slice(from) : list));
  return pieces;
};

const lengthsOf = list => {
  const lengths = new Uint32Array(list.length);
  for (let i = 0; i < list.length; i++) lengths[i] = list[i].length;
  return lengths;
};
const join = list => (list.length ? {text: joinSome(list), lengths: lengthsOf(list)} : NO_LIST);
const joinLong = list => {
  const [text, ...more] = joinPieces(list);
  return {text, ...(more.length && {more}), lengths: lengthsOf(list)};
};

const some = (joinAll, list) => (list.length ? joinAll(list) : undefined);

const partWith = (joinAll, {name, data}) => {
  if (typeof data === 'string') return {name, text: data};
  if (Buffer.isBuffer(data)) return {name, bytes: data};
  if (data.sheet) {
    const {head, tail, sheet} = data;
    const {block, rows, ends, spans, cols, types, values, styles, attributes} = sheet;
    return {
      name,
      sheet: {
        head,
        tail,
        // the write below puts its number here
        place: undefined,
        columns: block ? undefined : {rows, ends, spans, cols, types, values, styles},
        attributes: attributes.rows.length ? {rows: Uint32Array.from(attributes.rows), texts: joinAll(attributes.texts)} : undefined,
        xml: some(joinAll, sheet.xml),
        strings: some(joinAll, sheet.strings),
        formulas: some(joinAll, sheet.formulas),
      },
    };
  }
  const {count, rich, hasRepeats, joined} = data.strings;
  return {
    name,
    strings: {
      count,
      hasRepeats: !!hasRepeats,
      list: joined || joinAll(rich.size ? data.strings.list.map(text => text || '') : data.strings.list),
      rich: rich.size ? {places: Uint32Array.from(rich.keys()), texts: joinAll([...rich.values()])} : undefined,
    },
  };
};

const isTooLong = ({sheet, strings}) => {
  // as most parts of a workbook with pictures
  if (!sheet && !strings) return false;
  const {attributes, rich} = sheet || strings;
  const texts = sheet ? [sheet.xml, sheet.strings, sheet.formulas] : [strings && strings.list];
  texts.push(attributes && attributes.texts, rich && rich.texts);
  return texts.some(joined => joined && joined.text.length > limit.MAX);
};

// Almost no part is too long, so this looks at that only after its texts are joined. With it in `join`, a big
// export took 12% more memory in Bun
const toPart = part => {
  try {
    const made = partWith(join, part);
    if (!isTooLong(made)) return made;
  } catch (error) {
    // Node has no string that long
  }
  return partWith(joinLong, part);
};

// All the parts for the engine. The sheets that share a block have their places in one array
const toParts = parts => {
  const packed = parts.map(toPart);
  const places = [];
  let block;
  parts.forEach(({data: {sheet}}, i) => {
    if (!sheet || !sheet.block) return;
    ({block} = sheet);
    packed[i].sheet.place = places.length;
    places.push(...sheet.place);
  });
  return [packed, block && {columns: block, places: Uint32Array.from(places)}];
};

// An older binary takes the attributes of each row, and each string with fonts, as an object, and wider columns
const widen = columns => columns && {...columns, cols: Uint32Array.from(columns.cols)};
const forOlder = (made, {data}) => {
  if (made.strings) {
    return {...made, strings: {...made.strings, rich: [...data.strings.rich].map(([index, text]) => ({index, text}))}};
  }
  if (!made.sheet) return made;
  const {rows, texts} = data.sheet.attributes;
  const attributes = rows.map((row, i) => ({row, before: texts[i * 3], middle: texts[i * 3 + 1], after: texts[i * 3 + 2]}));
  return {...made, sheet: {...made.sheet, columns: widen(made.sheet.columns), attributes}};
};

module.exports = () => {
  const native = load();
  // Node takes long to give a text as UTF-8, and Bun does not
  if (process.versions.bun && native.makesBytesFast) native.makesBytesFast();
  return {
    name: 'rust',
    // for StringTable in ../xlsx/fast-write.js. An older binary does not know what comes after the first piece
    joinPieces: native.TAKES_PIECES && joinPieces,

    async read(bytes, limits) {
      const entries = await call(native.read(bytes, limitsOf(limits)), limits.filled);
      entries.forEach(entry => {
        unpackStrings(entry);
        if (entry.sheet) unpack(entry.sheet);
      });
      return entries;
    },

    // Limits for this process, see lib/isolated. An older binary does not have it
    confine: native.confine && ((memory, parent) => native.confine(memory, RESERVE, parent)),

    // The old .xls. lib/xls makes a workbook of it. With `mayLack` the sheets say what is not there, and
    // without it that is an error. `onlyCells`: only the values, and what is wrong with something else does
    // not matter
    async readXls(bytes, limits = {}, mayLack = false, onlyCells = false) {
      const {filled = {}} = limits;
      const file = await call(native.readXls(bytes, limitsOf(limits), filled.only, mayLack, onlyCells), filled);
      file.meta = JSON.parse(file.meta);
      file.strings = textsOf(file.strings);
      file.caches.forEach(cache => {
        cache.meta = JSON.parse(cache.meta);
      });
      file.sheets.forEach(sheet => {
        sheet.meta = JSON.parse(sheet.meta);
        sheet.more = JSON.parse(sheet.more);
        unpack(sheet.cells);
      });
      return file;
    },

    // {sheets: [{index, name, state, kind}], hasMacros}, without the cells
    xlsSheets: native.xlsSheets && ((bytes, mayLack = false) => call((async () => native.xlsSheets(bytes, limitsOf({}), mayLack))())),

    // Reads a file in a zip while its bytes come. `read` gives a block, see types.js
    open(isSheet, isStored) {
      const reader = new native.StreamReader(isSheet, isStored);
      return {
        async read(bytes) {
          const block = await call(reader.read(bytes));
          unpackStrings(block);
          if (block.sheet) unpack(block.sheet);
          return block;
        },
        stop: () => reader.stop(),
      };
    },

    piece(part, {level}, isLast) {
      // Promises do not settle while a loop goes on, so this asks the engine how much waits
      const work = native.waiting() < MANY ? native.piece : native.pieceSync;
      const made = native.JOINS_ALL ? toPart(part) : forOlder(toPart(part), part);
      return call((async () => work(made, {level, isLast}))());
    },

    write(parts, level) {
      let [packed, block] = toParts(parts);
      const isBroken = ({strings}) => strings && strings.hasRepeats && ![strings.list.text, ...(strings.list.more || [])].every(isWellFormed);
      if (packed.some(isBroken)) [packed, block] = toParts(withoutRepeats(parts));
      if (!native.JOINS_ALL) {
        packed = packed.map((made, i) => forOlder(made, parts[i]));
        block = block && {...block, columns: widen(block.columns)};
      }
      return call(native.write(packed, level, block));
    },
  };
};
