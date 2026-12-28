// The Rust engine. native/src/lib.rs is the other side of this file.
const {createRequire} = require('module');
const fs = require('fs');
const path = require('path');
const {tooBig, over, maxTotal, MAX_FILE} = require('./limits');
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
  maxFile: MAX_FILE,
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

const NONE = new Uint32Array(0);
const NO_TEXTS = new Texts({text: '', ends: NONE});
const NO_SHARES = {data: NONE, names: []};
const NO_LIST = {text: '', lengths: NONE};

// the engine leaves out what a sheet does not have
const unpack = sheet => {
  sheet.strings = sheet.strings ? new Texts(sheet.strings) : NO_TEXTS;
  sheet.formulas = sheet.formulas ? new Texts(sheet.formulas) : NO_TEXTS;
  if (!sheet.shares) sheet.shares = NO_SHARES;
};

// strings to go as one
const join = list => {
  if (!list.length) return NO_LIST;
  const lengths = new Uint32Array(list.length);
  for (let i = 0; i < list.length; i++) lengths[i] = list[i].length;
  // the character after each string keeps the surrogates of two strings apart. The engine looks at
  // the whole text for characters that XML does not take, so it must not be one of them
  return {text: `${list.join(' ')} `, lengths};
};

const some = list => (list.length ? join(list) : undefined);

const toPart = ({name, data}) => {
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
        attributes: attributes.length ? attributes : undefined,
        xml: some(sheet.xml),
        strings: some(sheet.strings),
        formulas: some(sheet.formulas),
      },
    };
  }
  const {count, list, rich, hasRepeats} = data.strings;
  return {
    name,
    strings: {
      count,
      hasRepeats: !!hasRepeats,
      list: join(rich.size ? list.map(text => text || '') : list),
      rich: [...rich].map(([index, text]) => ({index, text})),
    },
  };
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

module.exports = () => {
  const native = load();
  return {
    name: 'rust',

    async read(bytes, limits) {
      const entries = await call(native.read(bytes, limitsOf(limits)), limits.filled);
      entries.forEach(entry => {
        if (entry.strings) entry.strings = new Texts(entry.strings);
        if (entry.sheet) unpack(entry.sheet);
      });
      return entries;
    },

    // Limits for this process, see lib/isolated. An older binary does not have it
    confine: native.confine && ((memory, parent) => native.confine(memory, RESERVE, parent)),

    // The old .xls. lib/xls makes a workbook of it. With `mayLack` the sheets say what is not there, and
    // without it that is an error
    async readXls(bytes, limits = {}, mayLack = false) {
      const {filled = {}} = limits;
      const file = await call(native.readXls(bytes, limitsOf(limits), filled.only, mayLack), filled);
      file.meta = JSON.parse(file.meta);
      file.strings = new Texts(file.strings);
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
          if (block.strings) block.strings = new Texts(block.strings);
          if (block.sheet) unpack(block.sheet);
          return block;
        },
        stop: () => reader.stop(),
      };
    },

    piece(part, {level}, isLast) {
      // Promises do not settle while a loop goes on, so this asks the engine how much waits
      const work = native.waiting() < MANY ? native.piece : native.pieceSync;
      return call((async () => work(toPart(part), {level, isLast}))());
    },

    write(parts, level) {
      let [packed, block] = toParts(parts);
      const isBroken = ({strings}) => strings && strings.hasRepeats && !isWellFormed(strings.list.text);
      if (packed.some(isBroken)) [packed, block] = toParts(withoutRepeats(parts));
      return call(native.write(packed, level, block));
    },
  };
};
