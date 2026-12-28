// XML has no place for the characters below the space, and makes \n of \r and of \r\n. Excel writes such
// a character with its number in the texts of the shared strings and of the notes: a_x000D_b.
//
// ExcelJS leaves them out, and scripts count on that to clean their texts. So they are written only if
// somebody asks for them, or for a file that has such codes. See `hasCodes` in keep/xml.js.
const SharedStringXform = require('./xform/strings/shared-string-xform');
const {xmlEncode} = require('../utils/utils');

/* eslint-disable no-control-regex */
const CONTROLS = /[\0-\x08\x0b-\x1f\x7f\ufffe\uffff]/;
// and what looks like a code
const TO_CODE = /[\0-\x08\x0b-\x1f\x7f\ufffe\uffff]|_(?=x[0-9a-f]{4}_)/gi;
/* eslint-enable no-control-regex */

const xform = new SharedStringXform();

// a file may have the same few in many thousands of texts
const codes = new Map();
const codeOf = c => {
  let code = codes.get(c);
  if (code === undefined) {
    code = `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`;
    codes.set(c, code);
  }
  return code;
};
const encode = text => text.replace(TO_CODE, codeOf);
const encodeAll = texts => texts.map(item => (typeof item.text === 'string' ? {...item, text: encode(item.text)} : item));
// TextXform takes the codes for a text of the user and escapes their _
const unescape = xml => xml.replace(/_x005F_(?=x[0-9A-F]{4}_)/gi, '_');

// Calls `render` with texts that have codes and gives the right XML. `texts` is [{text}], as in richText
const withCodes = (texts, render) => {
  const isNeeded = texts.some(({text}) => typeof text === 'string' && CONTROLS.test(text));
  return isNeeded ? unescape(render(encodeAll(texts))) : render(texts);
};

// the same as `unescape(xform.toXml(encode(text)))`
const plainXml = text => {
  const encoded = encode(text);
  const space = /^\s|\n|\s$/.test(encoded) ? ' xml:space="preserve"' : '';
  return `<si><t${space}>${xmlEncode(encoded)}</t></si>`;
};

// The XML of a text or of a {richText} for the shared strings if it has such characters
const stringXml = value => {
  if (typeof value === 'string') {
    return CONTROLS.test(value) ? plainXml(value) : undefined;
  }
  const {richText} = value || {};
  if (!richText || !richText.some(({text}) => typeof text === 'string' && CONTROLS.test(text))) return undefined;
  return withCodes(richText, texts => xform.toXml({richText: texts}));
};

// For the `phonetics` of the shared strings, that may have a text already: what to write for a value, or
// undefined for the usual XML. With `isAlone` nobody has to make that before
const phoneticsWith = phonetics => {
  if (phonetics) return (value, xml) => phonetics(value, xml) || stringXml(value);
  return Object.assign(value => stringXml(value), {isAlone: true});
};

module.exports = {withCodes, stringXml, phoneticsWith};
