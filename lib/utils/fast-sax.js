// The events of an XML that is one text, as the parser of saxes gives them, in much less time. This knows
// only what the files of spreadsheet programs have. For all the rest, and for each error, `read` gives null
// and saxes has the last word: comments, CDATA, a DOCTYPE, entities with a number, names that are not ASCII...
const Namespaces = require('./namespaces');

const PROLOG = /\ufeff?(?:<\?xml version="1\.0"(?: encoding="[A-Za-z][\w.-]*")?(?: standalone="(?:yes|no)")? ?\?>)?/y;
// a \r is a \n for a parser, and the others are errors or need two units
const UNUSUAL = /[^\t\n\x20-\ud7ff\ue000-\ufffd]|\]\]>/g;
const SPACES = /^[ \t\n]*$/;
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
const SLOTS = 1024;
const known = new Array(SLOTS).fill('');
const nameAt = (text, start, end, hash) => {
  const slot = hash & (SLOTS - 1);
  const name = known[slot];
  if (name.length === end - start && text.startsWith(name, start)) return name;
  return (known[slot] = Object.keys({[text.slice(start, end)]: 0})[0]);
};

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

// Where the elements of a text are, in the order of their start. `next` is the first one after the element
// and all that is in it
class Index {
  constructor() {
    this.starts = [];
    // the end of the name in the tag
    this.names = [];
    this.opens = [];
    this.closes = [];
    this.ends = [];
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

// {events, index}, or null
const read = text => {
  PROLOG.lastIndex = 0;
  let i = PROLOG.exec(text)[0].length;
  const events = [];
  // most programs write a line break here
  let first = i;
  while (first < text.length && text.charCodeAt(first) <= 32) first++;
  if (first > i) events.push({eventType: 'text', value: text.slice(i, first).replace(/\r\n?/g, '\n')});
  if (text.charCodeAt(first) !== 60) return null;
  UNUSUAL.lastIndex = first;
  if (UNUSUAL.test(text)) return null;

  const names = new Namespaces();
  const index = new Index();
  const {starts, names: nameEnds, opens, closes, ends, next} = index;
  // the open elements: their names in the text, their nodes and their places in the index
  const rawNames = [];
  const nodes = [];
  const places = [];
  let depth = 0;
  i = first;
  for (;;) {
    const tag = text.indexOf('<', i);
    if (tag < 0) break;
    if (tag > i) {
      let value = text.slice(i, tag);
      if (depth === 0) {
        if (!SPACES.test(value)) return null;
      } else if (value.includes('&')) {
        value = decode(value);
        if (value === undefined) return null;
      }
      events.push({eventType: 'text', value});
    }

    let at = tag + 1;
    let c = text.charCodeAt(at);
    if (c === 47) {
      if (depth === 0) return null;
      depth--;
      const name = rawNames[depth];
      if (!text.startsWith(name, at + 1)) return null;
      at += 1 + name.length;
      c = text.charCodeAt(at);
      while (c === 32 || c === 10 || c === 9) c = text.charCodeAt(++at);
      if (c !== 62) return null;
      events.push({eventType: 'closetag', value: nodes[depth]});
      const place = places[depth];
      closes[place] = tag;
      ends[place] = i = at + 1;
      next[place] = starts.length;
      continue;
    }

    // a second root
    if (depth === 0 && starts.length) return null;
    if (!(c < 128 && NAME[c] === 1)) return null;
    let hash = 0;
    do {
      hash = (hash * 31 + c) | 0;
      c = text.charCodeAt(++at);
    } while (c < 128 && NAME[c] !== 0);
    const name = nameAt(text, tag + 1, at, hash);
    const place = starts.push(tag) - 1;
    nameEnds.push(at);

    const attributes = {};
    let isSelfClosing = false;
    for (;;) {
      const before = at;
      while (c === 32 || c === 10 || c === 9) c = text.charCodeAt(++at);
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
        hash = (hash * 31 + c) | 0;
        c = text.charCodeAt(++at);
      } while (c < 128 && NAME[c] !== 0);
      if (c !== 61) return null;
      const key = nameAt(text, start, at, hash);
      const quote = text.charCodeAt(at + 1);
      if (quote !== 34 && quote !== 39) return null;
      at += 2;
      const from = at;
      let hasEntity = false;
      for (c = text.charCodeAt(at); c !== quote; c = text.charCodeAt(++at)) {
        // the end of the text is NaN
        if (!(c >= 32) || c === 60) return null;
        if (c === 38) hasEntity = true;
      }
      let value = text.slice(from, at);
      if (hasEntity) {
        value = decode(value);
        if (value === undefined) return null;
      }
      // twice, or a name that all objects have
      if (attributes[key] !== undefined) return null;
      attributes[key] = value;
      c = text.charCodeAt(++at);
    }
    i = at + 1;
    const node = names.node({name, attributes, isSelfClosing});
    events.push({eventType: 'opentag', value: node});
    opens.push(i);
    closes.push(i);
    ends.push(i);
    next.push(place + 1);
    if (isSelfClosing) {
      events.push({eventType: 'closetag', value: node});
    } else {
      rawNames[depth] = name;
      nodes[depth] = node;
      places[depth] = place;
      depth++;
    }
  }
  if (depth || !starts.length || !SPACES.test(text.slice(i))) return null;
  return {events, index};
};

module.exports = {read};
