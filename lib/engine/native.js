// The Rust engine. native/src/lib.rs is the other side of this file.
const {Refusal} = require('./types');

const load = () => {
  try {
    // eslint-disable-next-line import/no-dynamic-require
    return require(`../../native/oxcel.${process.platform}-${process.arch}.node`);
  } catch (error) {
    if (error.code === 'MODULE_NOT_FOUND') return null;
    throw error;
  }
};

const REFUSED = 'REFUSED ';

const call = async promise => {
  try {
    return await promise;
  } catch (error) {
    if (error.message.startsWith(REFUSED)) throw new Refusal(error.message.slice(REFUSED.length));
    throw new Error(error.message);
  }
};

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

// strings to go as one
const join = list => {
  const lengths = new Uint32Array(list.length);
  for (let i = 0; i < list.length; i++) lengths[i] = list[i].length;
  // the character after each string keeps the surrogates of two strings apart
  return {text: list.length ? `${list.join('\n')}\n` : '', lengths};
};

const toPart = ({name, data}) => {
  if (typeof data === 'string') return {name, text: data};
  if (Buffer.isBuffer(data)) return {name, bytes: data};
  if (data.sheet) {
    const {head, tail, sheet} = data;
    const xml = join(sheet.xml);
    const strings = join(sheet.strings);
    const formulas = join(sheet.formulas);
    return {name, sheet: {...sheet, head, tail, xml, strings, formulas}};
  }
  const {count, list, rich} = data.strings;
  return {
    name,
    strings: {
      count,
      list: join(rich.size ? list.map(text => text || '') : list),
      rich: [...rich].map(([index, text]) => ({index, text})),
    },
  };
};

module.exports = () => {
  const native = load();
  if (!native) return null;
  return {
    name: 'rust',

    async read(bytes, {maxRows, maxCols}) {
      const entries = await call(native.read(bytes, maxRows || 0, maxCols || 0));
      entries.forEach(entry => {
        if (entry.strings) entry.strings = new Texts(entry.strings);
        if (entry.sheet) {
          entry.sheet.strings = new Texts(entry.sheet.strings);
          entry.sheet.formulas = new Texts(entry.sheet.formulas);
        }
      });
      return entries;
    },

    write(parts, level) {
      return call(native.write(parts.map(toPart), level));
    },
  };
};
