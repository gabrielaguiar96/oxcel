/* eslint-disable max-classes-per-file */
// Pieces of XML as text. A file is parsed by its xform first, so the XML here is good: this only
// finds where the elements are, in one pass over the text, and puts pieces of two files together.
//
// An element is {name, local, attributes, start, open, close, end, isEmpty}. `attributes` is a Map
// of the names and the texts between the quotes. The content is from `open` to `close`.

const COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

// where the tag that starts at `i` ends. An attribute may have a > in it
const tagEnd = (text, i) => {
  for (let at = i; at < text.length; at++) {
    const c = text.charCodeAt(at);
    if (c === 62) return at;
    if (c === 34 || c === 39) {
      at = text.indexOf(text[at], at + 1);
      if (at < 0) return -1;
    }
  }
  return -1;
};

const attributesOf = tag => {
  const attributes = new Map();
  const next = /\s*([^\s=>/]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/y;
  for (let match = next.exec(tag); match; match = next.exec(tag)) {
    attributes.set(match[1], match[2] === undefined ? match[3].replace(/"/g, '&quot;') : match[2]);
  }
  return attributes;
};

const localOf = name => name.slice(name.indexOf(':') + 1);

// The tags that VML leaves open, as HTML does
const OPEN = /^(?:br|hr|img|input)$/i;
// their content is long and has none of them inside
const LONG = new Set(['sheetData', 'mergeCells', 'hyperlinks']);

// Most elements are looked at only for their name, so the attributes wait until somebody asks for them
const CODED = /[&<>"']/;
class Node {
  // the name ends at `stop`, and the tag at `end`
  constructor(text, start, stop, end) {
    this.name = text.slice(start + 1, stop);
    this.local = localOf(this.name);
    this.start = start;
    this.open = end + 1;
    this.isEmpty = text[end - 1] === '/';
    this.close = this.open;
    this.end = this.open;
    this._text = text;
    this._stop = stop;
    this._last = this.isEmpty ? end - 1 : end;
    this._attributes = undefined;
    // the same with their values decoded, if the parser had them
    this._given = undefined;
    // true if the index does not have what is in it
    this._isClosed = false;
  }

  get attributes() {
    if (!this._attributes) this._attributes = attributesOf(this._text.slice(this._stop, this._last));
    return this._attributes;
  }

  get names() {
    return this._given ? Object.keys(this._given) : [...this.attributes.keys()];
  }

  // the text of an attribute, as in `attributes`
  get(name) {
    if (this._given) {
      const value = this._given[name];
      if (value === undefined || !CODED.test(value)) return value;
    }
    return this.attributes.get(name);
  }
}

// {users, index} of each text. In a Map with the texts, V8 goes over all of each one to get its hash, and that takes
// longer than to compare a few. A file may have many sheets with the same text but for the rows
const FEW = 16;
class Places {
  constructor() {
    // length => a list of {text, users, index}, or a Map of them if it is long
    this.byLength = new Map();
    this.size = 0;
  }

  get(text) {
    const places = this.byLength.get(text.length);
    if (places === undefined || !Array.isArray(places)) return places && places.get(text);
    for (let i = 0; i < places.length; i++) if (places[i].text === text) return places[i];
    return undefined;
  }

  add(place) {
    const {length} = place.text;
    const places = this.byLength.get(length);
    this.size++;
    if (places === undefined) this.byLength.set(length, [place]);
    else if (!Array.isArray(places)) places.set(place.text, place);
    else if (places.push(place) > FEW) this.byLength.set(length, new Map(places.map(item => [item.text, item])));
  }

  delete({text}) {
    const places = this.byLength.get(text.length);
    this.size--;
    if (Array.isArray(places)) places.splice(places.findIndex(place => place.text === text), 1);
    else places.delete(text);
  }
}

// While a file is read, the places of the elements in the parts of it that the parser has seen already:
// {text: an Index of ../../utils/fast-sax.js}. Without them, somebody has to go over the text again.
// `places` is a new one each time that nobody reads: in one that lives as long as the program, V8 keeps what was there
// until its slow garbage collection comes, and that is all of the file
class Indexes {
  constructor() {
    this.places = undefined;
  }

  // two readings can have the same file at the same time
  hold(text) {
    if (!this.places) this.places = new Places();
    const place = this.places.get(text);
    if (place) place.users++;
    else this.places.add({text, users: 1, index: undefined});
  }

  release(text) {
    const place = this.places.get(text);
    if (--place.users) return;
    if (place.index) place.index.clear();
    this.places.delete(place);
    if (!this.places.size) this.places = undefined;
  }

  get(text) {
    const place = this.places && this.places.get(text);
    return place && place.index;
  }

  set(text, index) {
    this.places.get(text).index = index;
  }
}
const indexes = new Indexes();
// the ones that a part can have thousands of, and all of each is in the models
indexes.own = new Set(['conditionalFormatting', 'dataValidation', 'dxf']);
indexes.closed = new Set([
  ...'sheetData mergeCells rowBreaks definedNames numFmts fonts fills borders cellStyleXfs cellXfs cellStyles'.split(' '),
  ...indexes.own,
]);

const nodeAt = (text, {starts, opens, closes, nodes, names, closed}, k) => {
  let stop = starts[k] + 1;
  for (let c = text.charCodeAt(stop); c > 32 && c !== 47 && c !== 62; c = text.charCodeAt(stop)) stop++;
  const node = new Node(text, starts[k], stop, opens[k] - 1);
  node.close = closes[k];
  if (!node.isEmpty) node.end = text.indexOf('>', closes[k]) + 1;
  if (nodes[k]) node._given = nodes[k].attributes;
  if (closed.has(names[k])) node._isClosed = true;
  return node;
};

const childrenIn = (text, index, from, to) => {
  const {starts, next} = index;
  const list = [];
  for (let k = from ? index.after(from) : 0; k < starts.length && starts[k] < to; k = next[k]) {
    list.push(nodeAt(text, index, k));
  }
  return list;
};

// The elements in a piece of a text, or null if something is wrong
const childrenOf = (text, from = 0, to = text.length, isClosed = false) => {
  const index = indexes.places && !isClosed ? indexes.get(text) : undefined;
  if (index) return childrenIn(text, index, from, to);
  const list = [];
  let depth = 0;
  let node;
  let i = text.indexOf('<', from);
  while (i >= 0 && i < to) {
    const c = text[i + 1];
    let end;
    if (c === '!' || c === '?') {
      const close =
        c === '?' ? '?>' : (text.startsWith('<!--', i) && '-->') || (text.startsWith('<![CDATA[', i) && ']]>') || '>';
      end = text.indexOf(close, i);
      if (end < 0) return null;
      i = text.indexOf('<', end + close.length);
      continue;
    }
    end = tagEnd(text, i);
    if (end < 0) return null;
    if (c === '/') {
      depth--;
      if (depth < 0) return null;
      if (!depth) {
        node.close = i;
        node.end = end + 1;
        list.push(node);
      }
    } else {
      const isEmpty = text[end - 1] === '/';
      let stop = i + 1;
      while (stop < end && !' \t\r\n/'.includes(text[stop])) stop++;
      const name = text.slice(i + 1, stop);
      if (!depth) node = new Node(text, i, stop, end);
      if (isEmpty || OPEN.test(name)) {
        if (!depth) {
          node.close = end + 1;
          node.end = end + 1;
          node.isEmpty = true;
          list.push(node);
        }
      } else {
        depth++;
        if (depth === 1 && LONG.has(name)) {
          i = text.indexOf(`</${name}`, end);
          continue;
        }
      }
    }
    i = text.indexOf('<', end);
  }
  return depth ? null : list;
};

const rootOf = text => {
  const list = childrenOf(text);
  return list && list.length === 1 ? list[0] : undefined;
};

const innerOf = (text, node) => (node.isEmpty ? [] : childrenOf(text, node.open, node.close, node._isClosed) || []);

const tagOf = (name, attributes, content) => {
  let tag = `<${name}`;
  attributes.forEach((value, key) => (tag += ` ${key}="${value}"`));
  return content ? `${tag}>${content}</${name}>` : `${tag}/>`;
};

const hasScope = attributes => {
  for (const name of attributes.keys()) {
    if (name.startsWith('xmlns') || name.endsWith('Ignorable')) return true;
  }
  return false;
};

// The names that an element takes from the ones around it: {spaces: Map of prefix => URI,
// ignorable: Set of prefixes}
const scopeOf = (attributes, outer) => {
  // most elements say nothing of it. Nobody changes a scope, so it can be the same one
  if (outer && !hasScope(attributes)) return outer;
  const spaces = new Map(outer ? outer.spaces : []);
  const ignorable = new Set(outer ? outer.ignorable : []);
  attributes.forEach((value, name) => {
    if (name === 'xmlns') spaces.set('', value);
    else if (name.startsWith('xmlns:')) spaces.set(name.slice(6), value);
  });
  attributes.forEach((value, name) => {
    if (localOf(name) === 'Ignorable') value.split(/\s+/).forEach(prefix => prefix && ignorable.add(prefix));
  });
  return {spaces, ignorable};
};

// true if a text has names with this prefix. It may say so of a text that only looks like it
const uses = (xml, prefix) => {
  if (!prefix) return true;
  for (let at = xml.indexOf(`${prefix}:`); at >= 0; at = xml.indexOf(`${prefix}:`, at + 1)) {
    if (/[\s<"/]/.test(xml[at - 1] || ' ')) return true;
  }
  // these name the prefixes in a text
  const list = /(?:Requires|Ignorable|ProcessContent|MustUnderstand)\s*=\s*["']([^"'<]*)/g;
  for (let match = list.exec(xml); match; match = list.exec(xml)) {
    if (match[1].split(/[\s:]+/).includes(prefix)) return true;
  }
  return false;
};

// An element that goes to another place takes the namespaces with it. `main` is the namespace that
// a name without a prefix has in the other place
const alone = (xml, node, scope, main) => {
  const attributes = new Map(node.attributes);
  const ignorable = [];
  scope.spaces.forEach((uri, prefix) => {
    const name = prefix ? `xmlns:${prefix}` : 'xmlns';
    if (attributes.has(name) || (!prefix && uri === main) || !uses(xml, prefix)) return;
    attributes.set(name, uri);
    if (scope.ignorable.has(prefix)) ignorable.push(prefix);
  });
  if (ignorable.length) {
    const own = [...attributes.keys()].find(name => localOf(name) === 'Ignorable');
    if (own) {
      attributes.set(own, `${attributes.get(own)} ${ignorable.join(' ')}`);
    } else {
      attributes.set('xmlns:mc', COMPATIBILITY);
      attributes.set('mc:Ignorable', ignorable.join(' '));
    }
  }
  return attributes;
};

// If a text has a character as Excel writes those that XML has no place for. See ../control-characters.js.
// Most texts have no _x, and to look for it takes no time
const CODES = /_x(?:00(?:0[0-8bBcCdDeEfF]|1[0-9a-fA-F]|7[fF])|[fF]{3}[eEfF])_/;
const hasCodes = xml => xml.includes('_x') && CODES.test(xml);

// the roots with a prefix that Excel writes
const USUAL_ROOTS = new Set(['cp:coreProperties', 'xdr:wsDr', 'c:chartSpace', 'a:theme', 'xml']);
const placeOfRoot = text => {
  let at = text.startsWith('<?') ? text.indexOf('>') + 1 : 0;
  while (at < text.length && text.charCodeAt(at) <= 32) at++;
  return at;
};
// True for the root of a part as Excel writes it: <worksheet xmlns="...", or one of those. There are many small
// files, and a RegExp takes longer for the first texts
const isUsualRoot = text => {
  const at = placeOfRoot(text);
  const end = text.indexOf(' ', at);
  if (end < 0 || end > at + 50 || text[at] !== '<') return false;
  return text.startsWith('xmlns="', end + 1) || USUAL_ROOTS.has(text.slice(at + 1, end));
};

// Some programs write <x:sheet> and not <sheet>. Gives the text with the usual names, or the same one if
// they are usual or if a name without a prefix means something else there
const plainNames = text => (isUsualRoot(text) ? text : require('./usual-names').plainNames(text));

// The same for a drawing. `head` is the start of the text
const isUsualDrawing = head => head.startsWith('<xdr:wsDr ', placeOfRoot(head)) && head.includes(' xmlns:a=');
const usualDrawing = text => (isUsualDrawing(text.slice(0, 1024)) ? text : require('./usual-names').usualDrawing(text));

// JSON.parse makes this of a Buffer
const toData = data =>
  (data && data.type === 'Buffer' && !Buffer.isBuffer(data) ? Buffer.from(data.data) : data);

module.exports = {
  COMPATIBILITY,
  indexes,
  nodeAt,
  childrenOf,
  rootOf,
  innerOf,
  tagOf,
  scopeOf,
  alone,
  attributesOf,
  localOf,
  tagEnd,
  hasCodes,
  plainNames,
  isUsualDrawing,
  usualDrawing,
  toData,
};
