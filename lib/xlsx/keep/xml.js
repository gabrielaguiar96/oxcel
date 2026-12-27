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

// While a file is read, the places of the elements in the parts of it that the parser has seen already:
// {text: an Index of ../../utils/fast-sax.js}. Without them, somebody has to go over the text again
const indexes = new Map();
// the ones that a part can have thousands of, and all of each is in the models
indexes.own = new Set(['conditionalFormatting', 'dataValidation', 'dxf']);
indexes.closed = new Set([
  ...'sheetData mergeCells rowBreaks definedNames numFmts fonts fills borders cellStyleXfs cellXfs cellStyles'.split(' '),
  ...indexes.own,
]);

const nodeAt = (text, {starts, opens, closes, nodes, closed}, k) => {
  let stop = starts[k] + 1;
  for (let c = text.charCodeAt(stop); c > 32 && c !== 47 && c !== 62; c = text.charCodeAt(stop)) stop++;
  const node = new Node(text, starts[k], stop, opens[k] - 1);
  node.close = closes[k];
  if (!node.isEmpty) node.end = text.indexOf('>', closes[k]) + 1;
  if (nodes[k]) node._given = nodes[k].attributes;
  if (closed.has(k)) node._isClosed = true;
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
  const index = indexes.size && !isClosed ? indexes.get(text) : undefined;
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

const NAMESPACE = 'http://schemas.openxmlformats.org/';
const MAIN_NAMES = new Set([
  `${NAMESPACE}spreadsheetml/2006/main`,
  `${NAMESPACE}officeDocument/2006/extended-properties`,
]);
// the roots with a prefix that Excel writes
const USUAL_ROOTS = new Set(['cp:coreProperties', 'xdr:wsDr', 'c:chartSpace', 'a:theme', 'xml']);
// True for the root of a part as Excel writes it: <worksheet xmlns="...", or one of those. There are many small
// files, and a RegExp takes longer for the first texts
const isUsualRoot = text => {
  let at = text.startsWith('<?') ? text.indexOf('>') + 1 : 0;
  while (at < text.length && text.charCodeAt(at) <= 32) at++;
  const end = text.indexOf(' ', at);
  if (end < 0 || end > at + 50 || text[at] !== '<') return false;
  return text.startsWith('xmlns="', end + 1) || USUAL_ROOTS.has(text.slice(at + 1, end));
};
const FIRST_TAG = /<(?:([\w.-]+):)?([\w.-]+)(?=[\s/>])/;

// Some programs write <x:sheet> and not <sheet>. Gives the text with the usual names, or the same one if
// they are usual or if a name without a prefix means something else there. An attribute may still have the
// prefix, so the root goes on to declare it
const plainNames = text => {
  // as Excel writes it: nothing to do, and no time to lose
  if (isUsualRoot(text)) return text;
  const {0: start, 1: prefix, 2: local, index: at} = FIRST_TAG.exec(text.slice(0, 4096)) || {};
  const end = start ? tagEnd(text, at) : -1;
  if (end < 0) return text;
  const attributes = attributesOf(text.slice(at + start.length, end));
  if (attributes.has('xmlns')) return text;
  // the engines give a sheet without the prefix, but its root is as it was
  const own = prefix ? `xmlns:${prefix}` : [...attributes.keys()].find(name => MAIN_NAMES.has(attributes.get(name)));
  const uri = attributes.get(own);
  if (!own || !own.startsWith('xmlns:') || !MAIN_NAMES.has(uri)) return text;
  if (/\sxmlns\s*=|<!\[CDATA\[|<!--/.test(text) || text.indexOf(`${own}=`, end) >= 0) return text;
  const plain = `${text.slice(0, at)}<${local} xmlns="${uri}"${text.slice(at + start.length)}`;
  return prefix ? plain.split(`<${prefix}:`).join('<').split(`</${prefix}:`).join('</') : plain;
};

const DRAWINGS = new Map([
  [`${NAMESPACE}drawingml/2006/spreadsheetDrawing`, 'xdr'],
  [`${NAMESPACE}drawingml/2006/main`, 'a'],
]);
const INNER = new RegExp(`\\sxmlns:a\\s*=\\s*(["'])${NAMESPACE}drawingml/2006/main\\1`, 'g');

// `head` is the start of the text
const isUsualDrawing = head => /^(?:<\?[^>]*>\s*)?<xdr:wsDr\s/.test(head) && /\sxmlns:a=/.test(head);

// The same for a drawing, that needs the prefixes xdr and a. openpyxl writes <wsDr>, with the prefix a
// declared in each element that has it
const usualDrawing = text => {
  if (isUsualDrawing(text.slice(0, 1024))) return text;
  const {0: start, 2: local, index: at} = FIRST_TAG.exec(text.slice(0, 4096)) || {};
  const end = local === 'wsDr' ? tagEnd(text, at) : -1;
  // one without anything in it is as good as it is
  if (end < 0 || text[end - 1] === '/' || /<!\[CDATA\[|<!--/.test(text)) return text;
  const attributes = attributesOf(text.slice(at + start.length, end));
  const prefixes = new Map();
  attributes.forEach((uri, name) => {
    const [, prefix = ''] = /^xmlns(?::(.*))?$/.exec(name) || [false];
    const usual = DRAWINGS.get(uri);
    if (/^xmlns(:|$)/.test(name) && usual && usual !== prefix) prefixes.set(prefix, usual);
  });
  if (!prefixes.size) return text;

  // nothing is sure if a prefix means two things, or if a text names it
  const inside = text.slice(end);
  const isOdd = [...prefixes].some(
    ([prefix, usual]) =>
      attributes.has(`xmlns:${usual}`) ||
      new RegExp(`\\sxmlns${prefix && ':'}${prefix.replace(/\W/g, '\\$&')}\\s*=`).test(inside) ||
      (usual === 'xdr' && /\sxmlns:xdr\s*=/.test(inside)) ||
      (prefix && new RegExp(`[\\s"']${prefix.replace(/\W/g, '\\$&')}[\\s"']`).test(text))
  );
  if (isOdd || new Set(prefixes.values()).size < prefixes.size) return text;
  const others = inside.replace(INNER, '');
  if (/\sxmlns:a\s*=/.test(others)) return text;

  const renamed = new Map();
  attributes.forEach((value, name) => {
    const usual = /^xmlns(:|$)/.test(name) ? prefixes.get(name.slice(6)) : undefined;
    renamed.set(usual ? `xmlns:${usual}` : name, value);
  });
  renamed.set('xmlns:a', `${NAMESPACE}drawingml/2006/main`);
  const nameOf = (all, slash, prefix = '', name) =>
    (prefixes.has(prefix) ? `<${slash}${prefixes.get(prefix)}:${name}` : all);
  const names = /<(\/?)(?:([\w.-]+):)?([\w.-]+)(?=[\s/>])/g;
  const tag = tagOf('xdr:wsDr', renamed).slice(0, -2);
  return `${text.slice(0, at)}${tag}${others.replace(names, nameOf)}`;
};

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
