// The list of shared strings may have the same string more than once (see StringTable): it is
// faster to look for them in Rust. This does it in JavaScript, for when Rust cannot.
const {SHARED, ownColumns} = require('./types');

const unique = ({count, list, rich}) => {
  const found = new Map();
  const texts = [];
  const richTexts = new Map();
  const ids = new Uint32Array(list.length);
  for (let i = 0; i < list.length; i++) {
    const text = list[i];
    let id = text === null ? undefined : found.get(text);
    if (id === undefined) {
      id = texts.push(text) - 1;
      if (text === null) richTexts.set(id, rich.get(i));
      else found.set(text, id);
    }
    ids[i] = id;
  }
  return {strings: {count, list: texts, rich: richTexts, hasRepeats: false}, ids};
};

// the same parts, with each string only once
const withoutRepeats = parts => {
  const part = parts.find(({data}) => data.strings && data.strings.hasRepeats);
  if (!part) return parts;
  const {strings, ids} = unique(part.data.strings);
  return parts.map(one => {
    const {name, data} = one;
    if (one === part) return {name, data: {strings}};
    if (!data.sheet) return one;
    const sheet = ownColumns(data.sheet);
    const {types, values} = sheet;
    const changed = values.map((value, i) => (types[i] === SHARED ? ids[value] : value));
    return {name, data: {...data, sheet: {...sheet, values: changed}}};
  });
};

// JavaScript can have half of a surrogate pair, and UTF-8 cannot: two strings with different
// halves would be the same in Rust
const isWellFormed = text => (text.isWellFormed ? text.isWellFormed() : !/\p{Surrogate}/u.test(text));

module.exports = {withoutRepeats, isWellFormed};
