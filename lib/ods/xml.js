// The XML of an .ods, as a tree of small nodes: {name, attributes, children}, where a child may be a text. The names have
// the usual prefixes, whatever those of the file are
const {SaxParser} = require('../utils/sax');
const {xmlEncode} = require('../utils/utils');

const OASIS = 'urn:oasis:names:tc:opendocument:xmlns:';
const NAMESPACES = {
  office: `${OASIS}office:1.0`,
  style: `${OASIS}style:1.0`,
  text: `${OASIS}text:1.0`,
  table: `${OASIS}table:1.0`,
  draw: `${OASIS}drawing:1.0`,
  fo: `${OASIS}xsl-fo-compatible:1.0`,
  xlink: 'http://www.w3.org/1999/xlink',
  dc: 'http://purl.org/dc/elements/1.1/',
  meta: `${OASIS}meta:1.0`,
  number: `${OASIS}datastyle:1.0`,
  svg: `${OASIS}svg-compatible:1.0`,
  form: `${OASIS}form:1.0`,
  config: `${OASIS}config:1.0`,
  manifest: `${OASIS}manifest:1.0`,
  of: `${OASIS}of:1.2`,
  css3t: 'http://www.w3.org/TR/css3-text/',
  loext: 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0',
  calcext: 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0',
};
const PREFIXES = new Map(Object.keys(NAMESPACES).map(prefix => [NAMESPACES[prefix], prefix]));

// how much of the text goes to the parser at once
const PIECE = 1024 * 1024;

// Calls `open(name, attributes)`, `close(name)` and `text(text)`
const parse = (bytes, {open, close, text}) => {
  // the prefixes of the file that are not the usual ones
  const others = new Map();
  const usual = name => {
    if (!others.size) return name;
    const at = name.indexOf(':');
    const prefix = at < 0 ? '' : name.slice(0, at);
    return others.has(prefix) ? `${others.get(prefix)}:${name.slice(at + 1)}` : name;
  };
  const parser = new SaxParser();
  parser.on('error', error => {
    throw error;
  });
  parser.on('opentag', ({name, attributes}) => {
    let own = attributes;
    // eslint-disable-next-line no-restricted-syntax
    for (const key in attributes) {
      if (key.startsWith('xmlns')) {
        const prefix = PREFIXES.get(attributes[key]);
        const other = key.slice(6);
        if (prefix && prefix !== other) others.set(other, prefix);
      }
    }
    if (others.size) {
      own = {};
      Object.keys(attributes).forEach(key => {
        // an attribute without a prefix has no namespace
        own[key.includes(':') ? usual(key) : key] = attributes[key];
      });
    }
    open(usual(name), own);
  });
  parser.on('closetag', ({name}) => close(usual(name)));
  parser.on('text', text);
  parser.on('cdata', text);
  const {StringDecoder} = require('string_decoder');
  const decoder = new StringDecoder('utf8');
  for (let at = 0; at < bytes.length; at += PIECE)
    parser.write(decoder.write(bytes.slice(at, at + PIECE)));
  parser.write(decoder.end()).close();
};

const node = (name, attributes) => ({name, attributes, children: []});

// all of a part as a tree
const treeOf = bytes => {
  const root = node('', {});
  const open = [root];
  parse(bytes, {
    open(name, attributes) {
      const next = node(name, attributes);
      open[open.length - 1].children.push(next);
      open.push(next);
    },
    close: () => open.pop(),
    text: text => open[open.length - 1].children.push(text),
  });
  return root;
};

const childrenOf = (parent, name) =>
  parent ? parent.children.filter(child => child.name === name) : [];
const childOf = (parent, name) =>
  parent ? parent.children.find(child => child.name === name) : undefined;
// the one at the end of a path of names
const find = (parent, ...names) => names.reduce(childOf, parent);
const textOf = item => (typeof item === 'string' ? item : item.children.map(textOf).join(''));

const attributesOf = attributes => {
  let text = '';
  Object.keys(attributes || {}).forEach(name => {
    const value = attributes[name];
    if (value !== undefined)
      text += ` ${name}="${xmlEncode(String(value)).replace(
        /[\n\r\t]/g,
        c => `&#${c.charCodeAt(0)};`
      )}"`;
  });
  return text;
};
// an element as text. Children that are nothing are not there
const element = (name, attributes, ...children) => {
  const inside = children.flat(Infinity).filter(Boolean).join('');
  return inside
    ? `<${name}${attributesOf(attributes)}>${inside}</${name}>`
    : `<${name}${attributesOf(attributes)}/>`;
};

module.exports = {
  NAMESPACES,
  parse,
  treeOf,
  node,
  childrenOf,
  childOf,
  find,
  textOf,
  attributesOf,
  element,
  xmlEncode,
};
