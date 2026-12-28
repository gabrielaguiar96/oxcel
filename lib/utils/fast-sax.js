// What the parser of sax.js finds in an XML that is one text, in much less time. This knows
// only what the files of spreadsheet programs have. For all the rest, and for each error, `read` gives null
// and sax.js has the last word: comments, CDATA, a DOCTYPE, entities with a number, names that are not ASCII...
/* eslint-disable no-bitwise, max-classes-per-file */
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
const ENTITIES = new Map(Object.entries({amp: '&', gt: '>', lt: '<', quot: '"', apos: '\''}));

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
// in an object. To cut and compare takes less than half of the time of `startsWith`
const PLACES = 4096;
const known = new Array(PLACES).fill('');
// the last value of each name. Many attributes have the same one again and again, like the type of a rel, and
// who looks for it in a Map finds one string in less time than many. They have no entities and no quotes
const SLOTS = 1024;
const values = new Array(SLOTS).fill('');
const LONG = 24;
const SHORT = 4096;
// also a < and what is a space for a parser: `read` leaves these to sax.js
const SPECIAL = /[^\x20-\ud7ff\ue000-\ufffd]|[&"'<]/;
const UNUSUAL = /[^\x20-\ud7ff\ue000-\ufffd]|</;
const nameFrom = (own, place) => {
  let slot = place;
  for (let i = 0; i < 4; i++) {
    const name = known[slot];
    if (name === own) return name;
    if (!name) break;
    slot = (slot + 1) & (PLACES - 1);
  }
  return (known[slot] = Object.keys({[own]: 0})[0]);
};
const nameAt = (text, start, end, hash) => {
  const slot = hash & (PLACES - 1);
  const own = text.slice(start, end);
  const name = known[slot];
  // or two names want the same place
  return name.length === own.length && name === own ? name : nameFrom(own, slot);
};

// a \r is a \n for a parser
const withoutReturns = text => (text.includes('\r') ? text.replace(/\r\n?/g, '\n') : text);

// undefined for one that is not here
const decode = text => {
  let decoded = '';
  let from = 0;
  for (let at = text.indexOf('&'); at >= 0; at = text.indexOf('&', from)) {
    const end = text.indexOf(';', at);
    // the longest one has four letters
    const char = end > at && end < at + 6 ? ENTITIES.get(text.slice(at + 1, end)) : undefined;
    if (char === undefined) return undefined;
    decoded += text.slice(from, at) + char;
    from = end + 1;
  }
  return decoded + text.slice(from);
};

// Where the elements of a text are, in the order of their start. The content of one is from `opens` to `closes`,
// that are the same for <a/>. `next` is the first element after it and after all that is in it
class Index {
  constructor(closed) {
    // For an xform that reads while the text is parsed, this has only the names: many objects that stay cost time.
    // With `own`, a Set of names, it has the nodes but for these
    this.nodes = [];
    this.names = [];
    // the names of the elements whose content is not here
    this.closed = closed;
    this.starts = [];
    this.opens = [];
    this.closes = [];
    this.next = [];
  }

  clear() {
    this.nodes = this.names = this.starts = this.opens = this.closes = this.next = [];
    this.closed = undefined;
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

const isSpace = c => c === 32 || c === 10 || c === 9 || c === 13;
const isStart = c => c < 128 && NAME[c] === 1;

const skipSpaces = (text, from) => {
  let at = from;
  while (isSpace(text.charCodeAt(at))) at++;
  return at;
};

// where a name ends, and its hash
let hash = 0;
const nameEnd = (text, from) => {
  let at = from;
  let all = 0;
  for (let c = text.charCodeAt(at); c < 128 && NAME[c] !== 0; c = text.charCodeAt(++at)) {
    // all of it in 32 bits. With * 31 this is slow, for V8 takes the numbers of that for big ones
    all = (all << 5) ^ (all >>> 27) ^ c;
  }
  // The low bits are only of the last letters: `type` and `sqref` had the place of another name, as 18 of 100 uses did.
  // With this it is 1 of 100
  hash = all ^ (all >>> 9);
  return at;
};

// Names that most files have. Without them V8 makes fast code of `nameAt` when it has seen no new name for a while, and
// throws it away at the next one, with that of `readAttribute`
const USUAL = [
  'xmlns Id Type Target ContentType PartName Extension Default Override Relationship Relationships r:id r s t ref v c row',
  'count uniqueCount name id val rgb theme sheetId spans ht min max width customWidth style activeCell sqref sheet',
  'numFmtId fontId fillId borderId xfId applyNumberFormat applyFont applyFill font fill border xf sz color family',
];
USUAL.join(' ').split(' ').forEach(name => nameAt(name, 0, nameEnd(name, 0), hash));

// Where a short value ends, or the place after LONG characters of a longer one, or -1 if there is an error. All that is
// not plain has a mark in `isSpecial`
let isSpecial = false;
const valueEnd = (text, from, quote) => {
  isSpecial = false;
  const limit = from + LONG;
  for (let at = from; at < limit; at++) {
    const c = text.charCodeAt(at);
    if (c === quote) return at;
    // the end of the text is NaN
    if (!(c >= 32) || c === 60 || isUnusual(c)) return -1;
    if (c === 38 || c === 34 || c === 39) isSpecial = true;
  }
  return limit;
};

// how many tags `readSome` reads
const SOME = 64;
const ERROR = -2;

// for the rest of a text, when an xform has all that it wants
const NOBODY = {parseOpen() {}, parseText() {}, parseClose: () => true};

// One text. Its methods give false for what sax.js has to read.
// They are small for V8: in one long function with a loop in a loop it makes fast code for the inner one only, now and
// then, and that takes more time than no fast code
class Reader {
  constructor(text, closed, sink, own) {
    this.text = text;
    this.i = 0;
    // an xform that gets all at once, or nobody
    this.sink = sink;
    this.own = own;
    this.count = 0;
    this.events = [];
    this.nodes = [];
    this.names = new Namespaces();
    this.closed = closed;
    this.index = closed ? new Index(closed) : undefined;
    // how deep the element is that has nothing in the index, and the numbers of the open elements there
    this.closedAt = Infinity;
    this.indexPlaces = [];
    // the open elements: their names in the text, and their numbers or their names for the xform
    this.rawNames = [];
    this.places = [];
    this.depth = 0;
    this.tags = undefined;
    // of the start tag that is read now
    this.attributes = undefined;
    this.isSelfClosing = false;
  }

  // the text before a tag
  readText(from, to) {
    const {text, depth} = this;
    if (hasUnusual(text, from, to)) return false;
    let value = withoutReturns(text.slice(from, to));
    if (depth === 0) {
      if (!SPACES.test(value)) return false;
    } else if (value.includes('&')) {
      value = decode(value);
      if (value === undefined) return false;
    }
    if (this.sink) this.sink.parseText(value);
    else this.events.push(value);
    return true;
  }

  readEnd(tag) {
    const {text, index, indexPlaces} = this;
    if (this.depth === 0) return false;
    const depth = --this.depth;
    const name = this.rawNames[depth];
    let at = tag + 2 + name.length;
    if (text.slice(tag + 2, at) !== name) return false;
    if (text.charCodeAt(at) !== 62) {
      at = skipSpaces(text, at);
      if (text.charCodeAt(at) !== 62) return false;
    }
    if (!this.sink) this.events.push(this.places[depth]);
    else if (!this.sink.parseClose(this.places[depth])) this.sink = NOBODY;
    if (depth <= this.closedAt) {
      this.closedAt = Infinity;
      if (index) {
        index.closes[indexPlaces[depth]] = tag;
        index.next[indexPlaces[depth]] = index.names.length;
      }
    }
    this.i = at + 1;
    return true;
  }

  // One attribute from `start`, for an element with the hash `ofElement`. Gives where it ends, or -1
  readAttribute(start, ofElement) {
    const {text, attributes} = this;
    if (!isStart(text.charCodeAt(start))) return -1;
    let at = nameEnd(text, start);
    if (text.charCodeAt(at) !== 61) return -1;
    const key = nameAt(text, start, at, hash);
    const quote = text.charCodeAt(at + 1);
    if (quote !== 34 && quote !== 39) return -1;
    at += 2;
    const from = at;
    const slot = (hash ^ ofElement) & (SLOTS - 1);
    let value = values[slot];
    if (text.charCodeAt(at + value.length) === quote && text.slice(at, at + value.length) === value) {
      at += value.length;
    } else {
      at = valueEnd(text, from, quote);
      if (at < 0) return -1;
      if (text.charCodeAt(at) !== quote) {
        at = text.indexOf(quote === 34 ? '"' : '\'', at);
        if (at < 0) return -1;
        value = text.slice(from, at);
        isSpecial = SPECIAL.test(value);
        if (isSpecial && UNUSUAL.test(value)) return -1;
      } else {
        value = text.slice(from, at);
      }
      if (!isSpecial) {
        values[slot] = value;
      } else if (value.includes('&')) {
        value = decode(value);
        if (value === undefined) return -1;
      }
    }
    // twice, or a name that all objects have
    if (attributes[key] !== undefined) return -1;
    attributes[key] = value;
    return at + 1;
  }

  // The attributes, from where the name ends. Gives where the tag ends, or -1
  readAttributes(from, ofElement) {
    const {text} = this;
    let at = from;
    this.attributes = {};
    this.isSelfClosing = false;
    for (;;) {
      const before = at;
      let c = text.charCodeAt(at);
      if (isSpace(c)) {
        at = skipSpaces(text, at);
        c = text.charCodeAt(at);
      }
      if (c === 62) return at;
      if (c === 47) {
        this.isSelfClosing = true;
        return text.charCodeAt(at + 1) === 62 ? at + 1 : -1;
      }
      if (at === before) return -1;
      at = this.readAttribute(at, ofElement);
      if (at < 0) return -1;
    }
  }

  // The same for a tag that was there before with all its attributes, or -1 if they are new
  readKnown(tag, ofElement) {
    if (!this.tags) this.tags = new Tags();
    const {text, tags} = this;
    const slot = ofElement & (Tags.SIZE - 1);
    if (tags.misses[slot] >= Tags.PATIENCE) return -1;
    const last = tags.texts[slot];
    if (!last || text.slice(tag, tag + last.length) !== last) return -1;
    tags.misses[slot] = 0;
    this.attributes = {...tags.attributes[slot]};
    this.isSelfClosing = tags.selfClosing[slot];
    return tag + last.length - 1;
  }

  // for the next time. `at` is where the tag ends
  keepTag(tag, at, ofElement) {
    const {text, tags} = this;
    const slot = ofElement & (Tags.SIZE - 1);
    if (tags.misses[slot] >= Tags.PATIENCE) return;
    tags.misses[slot]++;
    tags.texts[slot] = text.slice(tag, at + 1);
    tags.attributes[slot] = this.attributes;
    tags.selfClosing[slot] = this.isSelfClosing;
  }

  addToIndex(node, tag, depth) {
    const {index, i} = this;
    const number = index.names.push(node.name) - 1;
    if (this.own) index.nodes.push(this.own.has(node.name) ? undefined : node);
    else if (!this.sink) index.nodes.push(node);
    index.starts.push(tag);
    index.opens.push(i);
    index.closes.push(i);
    index.next.push(number + 1);
    if (node.isSelfClosing) return;
    this.indexPlaces[depth] = number;
    if (this.closed.has(node.name)) this.closedAt = depth;
  }

  readStart(tag) {
    const {text, depth, sink} = this;
    // a second root
    if (depth === 0 && this.count) return false;
    if (!isStart(text.charCodeAt(tag + 1))) return false;
    const stop = nameEnd(text, tag + 1);
    const own = hash;
    const name = nameAt(text, tag + 1, stop, own);
    const c = text.charCodeAt(stop);
    const isLong = this.count > MANY && c !== 62 && c !== 47;
    let at = isLong ? this.readKnown(tag, own) : -1;
    if (at < 0) {
      // only here, and not in `readKnown` too: the fast code of this method is a lot shorter then
      at = this.readAttributes(stop, own);
      if (at < 0) return false;
      if (isLong) this.keepTag(tag, at, own);
    }
    this.i = at + 1;
    const {attributes, isSelfClosing} = this;
    const node = this.names.node({name, attributes, isSelfClosing});
    const place = this.count++;
    if (sink) {
      sink.parseOpen(node);
    } else {
      this.nodes.push(node);
      this.events.push(node);
    }
    if (this.index && this.closedAt === Infinity) this.addToIndex(node, tag, depth);
    if (!isSelfClosing) {
      this.rawNames[depth] = name;
      this.places[depth] = sink ? node.name : place;
      this.depth++;
    } else if (!sink) {
      this.events.push(place);
    } else if (!sink.parseClose(node.name)) {
      this.sink = NOBODY;
    }
    return true;
  }

  // Some tags from `tag`, and the text before each. Gives where the next one is, or -1 at the end of the text, or ERROR.
  // For a long loop V8 makes fast code while it runs, and then again for the next call. The work of one tag is here and
  // not in a method of its own: with one more call in between, the fast code of V8 is worse
  readSome(tag) {
    const {text} = this;
    let next = tag;
    for (let n = 0; n < SOME && next >= 0; n++) {
      if (next > this.i && !this.readText(this.i, next)) return ERROR;
      const isEnd = text.charCodeAt(next + 1) === 47;
      if (!(isEnd ? this.readEnd(next) : this.readStart(next))) return ERROR;
      next = text.indexOf('<', this.i);
    }
    return next;
  }

  read() {
    const {text, events, nodes, index} = this;
    PROLOG.lastIndex = 0;
    const start = PROLOG.exec(text)[0].length;
    // most programs write a line break here
    this.i = skipSpaces(text, start);
    if (this.i > start && !this.sink) events.push(withoutReturns(text.slice(start, this.i)));
    if (text.charCodeAt(this.i) !== 60) return null;
    // an error in a text
    if (text.includes(']]>')) return null;
    // not at each attribute that starts with x: that is one more thing for the fast code of the longest loop here
    this.names.look(text);
    let tag = this.i;
    while (tag >= 0) tag = this.readSome(tag);
    if (tag === ERROR) return null;
    if (this.depth || !this.count || !SPACES.test(text.slice(this.i))) return null;
    return {nodes, events, index};
  }
}

// null, or {nodes, events, index}. `nodes` are the elements as sax.js gives them, in the order of their start.
// `events` has a node where it starts, its number in `nodes` where it ends, and a text for each text.
// `index` is only there if somebody asks for it: `closed` is a Set with the names of the elements that nobody looks
// into, because they are long and all of them is in the models. To keep their nodes takes time
const read = (text, closed) => {
  const found = new Reader(text, closed).read();
  // a piece of a text keeps all of it in memory
  if (text.length > SHORT) values.fill('');
  return found;
};

// The same for an xform that reads at once, without a list of all. Gives {index}, or null: then the xform may have some
// of the text, and somebody has to begin again with a new one
const feed = (text, closed, xform, own) => {
  const found = new Reader(text, closed, xform, own).read();
  if (text.length > SHORT) values.fill('');
  return found && {index: found.index};
};

module.exports = {read, feed};
