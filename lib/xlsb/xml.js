const {xmlEncode} = require('../utils/utils');

// what a reader would make a space of
const SPACES = {'\n': '&#10;', '\r': '&#13;', '\t': '&#9;'};
const valueOf = value => {
  if (value === true) return '1';
  if (value === false) return '0';
  return typeof value === 'number'
    ? String(value)
    : xmlEncode(String(value)).replace(/[\n\r\t]/g, space => SPACES[space]);
};

// ` a="1" b="x"`, without those that are undefined
const attributesOf = attributes => {
  let text = '';
  Object.keys(attributes || {}).forEach(name => {
    if (attributes[name] !== undefined) text += ` ${name}="${valueOf(attributes[name])}"`;
  });
  return text;
};

// An element as text. Children that are nothing are not there
const element = (tag, attributes, ...children) => {
  const inside = children.flat(Infinity).filter(Boolean).join('');
  const start = `<${tag}${attributesOf(attributes)}`;
  return inside ? `${start}>${inside}</${tag}>` : `${start}/>`;
};

// XML has no place for these, so an .xlsx has their number in a text: _x000D_. So a text that looks like that has one
// more of them
// eslint-disable-next-line no-control-regex
const CODED = /[\0-\x08\x0b-\x1f\ufffe\uffff]|_(?=x[0-9a-f]{4}_)/gi;
const codeOf = c => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`;
const encodeText = text => xmlEncode(text.replace(CODED, codeOf));

const needsSpace = text => /^\s|\s$|[\n\t]/.test(text);
// <t> and others with a text, where a space at the end counts
const textElement = (tag, text) =>
  `<${tag}${needsSpace(text) ? ' xml:space="preserve"' : ''}>${encodeText(text)}</${tag}>`;

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

module.exports = {
  element,
  attributesOf,
  encodeText,
  textElement,
  needsSpace,
  HEAD,
  MAIN,
  REL,
};
