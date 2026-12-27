// The names that oxcel knows, for the parts of a program that writes them in another way
const {tagEnd, attributesOf, tagOf} = require('./xml');

const NAMESPACE = 'http://schemas.openxmlformats.org/';
const MAIN_NAMES = new Set([
  `${NAMESPACE}spreadsheetml/2006/main`,
  `${NAMESPACE}officeDocument/2006/extended-properties`,
]);
const FIRST_TAG = /<(?:([\w.-]+):)?([\w.-]+)(?=[\s/>])/;

// See plainNames in xml.js. An attribute may still have the prefix, so the root goes on to declare it
const plainNames = text => {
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

module.exports = {plainNames, isUsualDrawing, usualDrawing};
