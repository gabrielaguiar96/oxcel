// What the parser of saxes finds in an XML that is one text, in much less time. This knows
// only what the files of spreadsheet programs have. For all the rest, and for each error, `read` gives null
// and saxes has the last word: comments, CDATA, a DOCTYPE, entities with a number, names that are not ASCII...
const Namespaces = require('./namespaces');

const PROLOG = /\ufeff?(?:<\?xml version="1\.0"(?: encoding="[A-Za-z][\w.-]*")?(?: standalone="(?:yes|no)")? ?\?>)?/y;
// the characters between these two need two units, and the ones after LAST are errors. So are the ones before the
// space but for \t, \n and \r
const BEFORE_PAIRS = 0xd7ff;
const AFTER_PAIRS = 0xe000;
const LAST = 0xfffd;
const isUnusual = c => c > BEFORE_PAIRS && (c < AFTER_PAIRS || c > LAST);
const hasUnusual = (text, from, to) => {
  for (let i = from; i < to; i++) {
    const c = text.charCodeAt(i);
    if (isUnusual(c) || (c < 32 && c !== 10 && c !== 13 && c !== 9)) return true;
  }
  return false;
};
const SPACES = /^[ \t\n\r]*$/;
const ENTITIES = {amp: '&', gt: '>', lt: '<', quot: '"', apos: '\''};

// 1 for the characters that a name starts with, 2 for the others that it can have
const NAME = new Uint8Array(128);
const mark = (from, to, kind) => NAME.fill(kind, from.charCodeAt(0), to.charCodeAt(0) + 1);
mark('a', 'z', 1);
mark('A', 'Z', 1);
mark('_', '_', 1);
mark(':', ':', 1);
mark('0', '9', 2);
mark('-', '.', 2);

// Files have few names, many times. All that have one get the same string, which is one that V8 finds fast
// in an object
// (To cut and compare takes less than half of the time of `startsWith`)
const SLOTS = 1024;
const known = new Array(SLOTS).fill('');
// the last value of each name. Many attributes have the same one again and again, like the type of a rel, and
// who looks for it in a Map finds one string in less time than many. They have no entities and no quotes
const values = new Array(SLOTS).fill('');
const LONG = 24;
const SHORT = 4096;
// also a < and what is a space for a parser: `read` leaves these to saxes
const SPECIAL = /[^\x20-\ud7ff\ue000-\ufffd]|[&"'<]/;
const UNUSUAL = /[^\x20-\ud7ff\ue000-\ufffd]|</;
const nameAt = (text, start, end, hash) => {
  // two names may want the same place
  let slot = hash & (SLOTS - 1);
  const own = text.slice(start, end);
  for (let i = 0; i < 4; i++) {
    const name = known[slot];
    if (name.length === own.length && name === own) return name;
    if (!name) break;
    slot = (slot + 1) & (SLOTS - 1);
  }
  return (known[slot] = Object.keys({[own]: 0})[0]);
};

// a \r is a \n for a parser
const withoutReturns = text => (text.includes('\r') ? text.replace(/\r\n?/g, '\n') : text);

// undefined for one that is not here
const decode = text => {
  let isGood = true;
  const decoded = text.replace(/&([^&;]*);?/g, (all, name) => {
    const char = all.endsWith(';') && Object.prototype.hasOwnProperty.call(ENTITIES, name) ? ENTITIES[name] : undefined;
    if (char === undefined) isGood = false;
    return char;
  });
  return isGood ? decoded : undefined;
};

// Where the elements of a text are, in the order of their start. The content of one is from `opens` to `closes`,
// that are the same for <a/>. `next` is the first element after it and after all that is in it
class Index {
  constructor() {
    this.nodes = [];
    // the elements whose content is not here
    this.closed = new Set();
    this.starts = [];
    this.opens = [];
    this.closes = [];
    this.next = [];
  }

  // the first element that starts at `from` or later
  after(from) {
    const {starts} = this;
    let low = 0;
    let high = starts.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (starts[middle] < from) low = middle + 1;
      else high = middle;
    }
    return low;
  }
}

// The last start tag of each name in a long text. Shapes have the same ones again and again. A name with other
// values each time is left alone after some of them
class Tags {
  constructor() {
    this.texts = new Array(Tags.SIZE).fill('');
    this.attributes = new Array(Tags.SIZE).fill(undefined);
    this.selfClosing = new Array(Tags.SIZE).fill(false);
    this.misses = new Uint8Array(Tags.SIZE);
  }
}
Tags.SIZE = 256;
Tags.PATIENCE = 8;
const MANY = 200;

// null, or {nodes, events, index}. `nodes` are the elements as saxes gives them, in the order of their start.
// `events` has a node where it starts, its number in `nodes` where it ends, and a text for each text.
// `index` is only there if somebody asks for it: `closed` is a Set with the names of the elements that nobody looks
// into, because they are long and all of them is in the models. To keep their nodes takes time
const read = (text, closed) => {
  PROLOG.lastIndex = 0;
  let i = PROLOG.exec(text)[0].length;
  const events = [];
  // most programs write a line break here
  let first = i;
  while (first < text.length && text.charCodeAt(first) <= 32) first++;
  if (first > i) events.push(withoutReturns(text.slice(i, first)));
  if (text.charCodeAt(first) !== 60) return null;
  // an error in a text
  if (text.includes(']]>')) return null;

  const names = new Namespaces();
  const nodes = [];
  const index = closed && new Index();
  // how deep the element is that has nothing in the index, and the numbers of the open elements there
  let closedAt = Infinity;
  const indexPlaces = [];
  // the open elements: their names in the text and their numbers
  const rawNames = [];
  const places = [];
  let depth = 0;
  let tags;
  i = first;
  for (;;) {
    const tag = text.indexOf('<', i);
    if (tag < 0) break;
    if (tag > i) {
      if (hasUnusual(text, i, tag)) return null;
      let value = withoutReturns(text.slice(i, tag));
      if (depth === 0) {
        if (!SPACES.test(value)) return null;
      } else if (value.includes('&')) {
        value = decode(value);
        if (value === undefined) return null;
      }
      events.push(value);
    }

    let at = tag + 1;
    let c = text.charCodeAt(at);
    if (c === 47) {
      if (depth === 0) return null;
      depth--;
      const name = rawNames[depth];
      if (text.slice(at + 1, at + 1 + name.length) !== name) return null;
      at += 1 + name.length;
      c = text.charCodeAt(at);
      while (c === 32 || c === 10 || c === 9 || c === 13) c = text.charCodeAt(++at);
      if (c !== 62) return null;
      const place = places[depth];
      events.push(place);
      if (depth <= closedAt) {
        closedAt = Infinity;
        if (index) {
          index.closes[indexPlaces[depth]] = tag;
          index.next[indexPlaces[depth]] = index.nodes.length;
        }
      }
      i = at + 1;
      continue;
    }

    // a second root
    if (depth === 0 && nodes.length) return null;
    if (!(c < 128 && NAME[c] === 1)) return null;
    let hash = 0;
    do {
      hash = (hash << 5) ^ (hash >>> 27) ^ c;
      c = text.charCodeAt(++at);
    } while (c < 128 && NAME[c] !== 0);
    const name = nameAt(text, tag + 1, at, hash);
    const nameHash = hash;

    let attributes;
    let isSelfClosing = false;
    let tagSlot = -1;
    if (nodes.length > MANY && c !== 62 && c !== 47) {
      if (!tags) tags = new Tags();
      const slot = hash & (Tags.SIZE - 1);
      if (tags.misses[slot] < Tags.PATIENCE) {
        const known = tags.texts[slot];
        if (known && text.slice(tag, tag + known.length) === known) {
          tags.misses[slot] = 0;
          attributes = {...tags.attributes[slot]};
          isSelfClosing = tags.selfClosing[slot];
          at = tag + known.length - 1;
        } else {
          tags.misses[slot]++;
          tagSlot = slot;
        }
      }
    }
    const isKnown = attributes !== undefined;
    if (!isKnown) attributes = {};
    while (!isKnown) {
      const before = at;
      while (c === 32 || c === 10 || c === 9 || c === 13) c = text.charCodeAt(++at);
      if (c === 62) break;
      if (c === 47) {
        if (text.charCodeAt(++at) !== 62) return null;
        isSelfClosing = true;
        break;
      }
      if (at === before || !(c < 128 && NAME[c] === 1)) return null;
      const start = at;
      hash = 0;
      do {
        hash = (hash << 5) ^ (hash >>> 27) ^ c;
        c = text.charCodeAt(++at);
      } while (c < 128 && NAME[c] !== 0);
      if (c !== 61) return null;
      const key = nameAt(text, start, at, hash);
      const quote = text.charCodeAt(at + 1);
      if (quote !== 34 && quote !== 39) return null;
      at += 2;
      const from = at;
      const slot = (hash ^ nameHash) & (SLOTS - 1);
      let value = values[slot];
      if (text.charCodeAt(at + value.length) === quote && text.slice(at, at + value.length) === value) {
        at += value.length;
      } else {
        let isSpecial = false;
        const limit = at + LONG;
        for (c = text.charCodeAt(at); c !== quote && at < limit; c = text.charCodeAt(++at)) {
          // the end of the text is NaN
          if (!(c >= 32) || c === 60 || isUnusual(c)) return null;
          if (c === 38 || c === 34 || c === 39) isSpecial = true;
        }
        if (c !== quote) {
          at = text.indexOf(quote === 34 ? '"' : '\'', at);
          if (at < 0) return null;
          value = text.slice(from, at);
          isSpecial = SPECIAL.test(value);
          if (isSpecial && UNUSUAL.test(value)) return null;
        } else {
          value = text.slice(from, at);
        }
        if (!isSpecial) {
          values[slot] = value;
        } else if (value.includes('&')) {
          value = decode(value);
          if (value === undefined) return null;
        }
      }
      // twice, or a name that all objects have
      if (attributes[key] !== undefined) return null;
      attributes[key] = value;
      c = text.charCodeAt(++at);
    }
    i = at + 1;
    if (tagSlot >= 0) {
      tags.texts[tagSlot] = text.slice(tag, i);
      tags.attributes[tagSlot] = attributes;
      tags.selfClosing[tagSlot] = isSelfClosing;
    }
    const node = names.node({name, attributes, isSelfClosing});
    const place = nodes.push(node) - 1;
    events.push(node);
    if (index && closedAt === Infinity) {
      const number = index.nodes.push(node) - 1;
      index.starts.push(tag);
      index.opens.push(i);
      index.closes.push(i);
      index.next.push(number + 1);
      if (!isSelfClosing) {
        indexPlaces[depth] = number;
        if (closed.has(node.name)) {
          closedAt = depth;
          index.closed.add(number);
        }
      }
    }
    if (isSelfClosing) {
      events.push(place);
    } else {
      rawNames[depth] = name;
      places[depth] = place;
      depth++;
    }
  }
  // a piece of a text keeps all of it in memory
  if (text.length > SHORT) values.fill('');
  if (depth || !nodes.length || !SPACES.test(text.slice(i))) return null;
  return {nodes, events, index};
};

module.exports = {read};
