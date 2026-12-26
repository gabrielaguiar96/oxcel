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

// The elements in a piece of a text, or null if something is wrong
const childrenOf = (text, from = 0, to = text.length) => {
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
      if (!depth) {
        node = {name, local: localOf(name), start: i, open: end + 1, isEmpty};
        node.attributes = attributesOf(text.slice(stop, isEmpty ? end - 1 : end));
      }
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

const innerOf = (text, node) => (node.isEmpty ? [] : childrenOf(text, node.open, node.close) || []);

const tagOf = (name, attributes, content) => {
  let tag = `<${name}`;
  attributes.forEach((value, key) => (tag += ` ${key}="${value}"`));
  return content ? `${tag}>${content}</${name}>` : `${tag}/>`;
};

// The names that an element takes from the ones around it: {spaces: Map of prefix => URI,
// ignorable: Set of prefixes}
const scopeOf = (attributes, outer) => {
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

const NAMESPACE = 'http://schemas.openxmlformats.org/';
const MAIN_NAMES = new Set([
  `${NAMESPACE}spreadsheetml/2006/main`,
  `${NAMESPACE}officeDocument/2006/extended-properties`,
]);
const FIRST_TAG = /<(?:([\w.-]+):)?([\w.-]+)(?=[\s/>])/;

// Some programs write <x:sheet> and not <sheet>. Gives the text with the usual names, or the same one if
// they are usual or if a name without a prefix means something else there. An attribute may still have the
// prefix, so the root goes on to declare it
const plainNames = text => {
  // as Excel writes it: nothing to do, and no time to lose
  if (/^(?:<\?[^>]*>\s*)?<\w+ xmlns="/.test(text)) return text;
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

// JSON.parse makes this of a Buffer
const toData = data =>
  (data && data.type === 'Buffer' && !Buffer.isBuffer(data) ? Buffer.from(data.data) : data);

module.exports = {
  COMPATIBILITY,
  childrenOf,
  rootOf,
  innerOf,
  tagOf,
  scopeOf,
  alone,
  attributesOf,
  localOf,
  tagEnd,
  plainNames,
  toData,
};
