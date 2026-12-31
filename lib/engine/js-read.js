// The JavaScript engine: xlsx to packed sheets.
// It knows the XML that spreadsheets really have. What it does not know it refuses, or it gives
// the text of the cell for ExcelJS to parse.
const {EMPTY, NUMBER, SHARED, BOOLEAN, XML, STRING, RESULT, ERROR, FORMULA, Refusal} = require('./types');
const {filledCounter, toText, strings: longest} = require('./limits');
const {hasCode} = require('../utils/utils');
const zip = require('./zip');

const LT = 60; // <
const GT = 62; // >
const SLASH = 47;
const EQUALS = 61;

const ENTITIES = {amp: '&', lt: '<', gt: '>', quot: '"', apos: "'"};

// what XML does not allow in a text
// eslint-disable-next-line no-control-regex
const BAD_TEXT = /[\0-\x08\v\f\x0e-\x1f\ufffe\uffff]|\]\]>/;

// eslint-disable-next-line no-control-regex
const ATTRIBUTES = /^(?:[ \t\r\n]+[A-Za-z_:][\w:.-]*=(?:"[^"<&\0-\x1f]*"|'[^'<&\0-\x1f]*'))*[ \t\r\n]*\/?$/;

// `tag` is what comes after the name of an element. All that is not ` name="simple text"` is
// refused
const checkAttributes = tag => {
  // almost always
  if (/^(?: r="\d+")?(?: spans="[\d:]+")?(?: ht="[\d.]+")?\/?$/.test(tag)) return;
  const names = tag.match(/[\w:.-]+(?==["'])/g) || [];
  if (!ATTRIBUTES.test(tag) || new Set(names).size !== names.length) throw new Refusal('unusual attribute');
};

const checkGap = text => {
  if (/[^ \t\r\n]/.test(text)) throw new Refusal('text between the tags');
};

// 1 for the bytes that the value of an attribute of a cell may have
const SIMPLE = new Uint8Array(256).map((_, byte) => (byte < 32 || '"\'<>&'.includes(String.fromCharCode(byte)) ? 0 : 1));

const isSpace = byte => byte === 32 || byte === 10 || byte === 13 || byte === 9;

const decodeEntity = (match, name) => {
  let char = ENTITIES[name];
  if (char === undefined) {
    const number = /^#(?:x([0-9a-fA-F]+)|([0-9]+))$/.exec(name);
    const code = number ? parseInt(number[1] || number[2], number[1] ? 16 : 10) : 0;
    char = code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : '';
    if (!char || (code >= 0xd800 && code < 0xe000) || BAD_TEXT.test(char)) {
      throw new Refusal(`unknown entity ${match}`);
    }
  }
  return char;
};

const decodeGood = text => {
  if (text.includes('\r')) text = text.replace(/\r\n?/g, '\n');
  if (!text.includes('&')) return text;
  return text.replace(/&([^;&]*);?/g, decodeEntity);
};

// text of an XML node
const decode = text => {
  if (BAD_TEXT.test(text)) throw new Refusal('bad character');
  return decodeGood(text);
};

class Texts {
  constructor() {
    this.list = [];
  }

  push(text) {
    return this.list.push(text) - 1;
  }

  get(i) {
    return this.list[i];
  }

  get length() {
    return this.list.length;
  }
}

// See `shares` in types.js
class Shares {
  constructor() {
    this.data = [];
    this.names = [];
    this.numbers = new Map();
  }

  push(formula, {type, si, ref}) {
    this.data.push(formula, this.number(type), this.number(si), this.number(ref));
  }

  number(name) {
    if (name === undefined) return 0;
    let number = this.numbers.get(name);
    if (!number) {
      number = this.names.push(name);
      this.numbers.set(name, number);
    }
    return number;
  }
}

const readStrings = text => {
  const strings = new Texts();
  const xml = []; // {index, text} of the ones for the SharedStringXform of ExcelJS
  if (/<[!]|<\?(?!xml )/.test(text) || BAD_TEXT.test(text)) throw new Refusal('unusual shared strings');
  let head = '';
  let i = 0;
  for (;;) {
    const last = i;
    i = text.indexOf('<si', i);
    if (i < 0) return {strings, xml, head, tail: text.slice(last)};
    if (!last) head = text.slice(0, i);
    else if (last !== i) checkGap(text.slice(last, i));
    const open = text.indexOf('>', i);
    if (open < 0) throw new Refusal('cut shared strings');
    if (open !== i + 3 && !/[\s/]/.test(text[i + 3])) throw new Refusal('unusual shared strings');
    if (text.charCodeAt(open - 1) === SLASH) {
      xml.push({index: strings.push(''), text: text.slice(i, open + 1)});
      i = open + 1;
      continue;
    }
    const close = text.indexOf('</si>', open);
    if (close < 0) throw new Refusal('cut shared strings');

    // almost always <si><t>text</t></si>
    let simple = false;
    if (open === i + 3 && text.startsWith('<t', open + 1)) {
      const from = text.indexOf('>', open + 1) + 1;
      const tag = text.slice(open + 3, from - 1);
      const to = text.indexOf('<', from);
      if ((tag === '' || tag === ' xml:space="preserve"') && to === close - 4 && text.startsWith('</t>', to)) {
        const string = text.slice(from, to);
        if (!string.includes('_x')) {
          strings.push(decodeGood(string));
          simple = true;
        }
      }
    }
    if (!simple) xml.push({index: strings.push(''), text: text.slice(i, close + 5)});
    i = close + 5;
  }
};

// The same from the bytes, some at a time: all of them can be too long for a string
const PIECE = 1 << 26;
const readAllStrings = (bytes, piece = Math.min(PIECE, longest.MAX / 2)) => {
  let all;
  for (let from = 0; from < bytes.length || !all; ) {
    let to = from + piece < bytes.length ? bytes.lastIndexOf('</si>', from + piece, 'latin1') + 5 : bytes.length;
    // one string that is longer than a piece
    if (to <= from + 4) to = bytes.indexOf('</si>', from + piece, 'latin1') + 5;
    if (to === 4) to = bytes.length;
    const part = readStrings(toText(bytes, from, to));
    if (!all) all = part;
    else {
      // what is between two pieces
      checkGap(all.tail + part.head);
      const {length} = all.strings;
      for (const {index, text} of part.xml) all.xml.push({index: index + length, text});
      for (const text of part.strings.list) all.strings.push(text);
      all.tail = part.tail;
    }
    from = to;
  }
  return all;
};

const attributeOf = (tag, name) => {
  const match = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  if (!match) return undefined;
  return match[1] === undefined ? match[2] : match[1];
};

// a number that parseFloat and every other parser read in the same way, or NaN
const toNumber = (bytes, from, to) => {
  if (to - from < 16) {
    let n = 0;
    let i = from;
    for (; i < to; i++) {
      const digit = bytes[i] - 48;
      if (digit < 0 || digit > 9) break;
      n = n * 10 + digit;
    }
    if (i === to) return to > from ? n : NaN;
  }
  const text = bytes.latin1Slice(from, to);
  return /^[-+.eE0-9]+$/.test(text) ? Number(text) : NaN;
};

const toInteger = (bytes, from, to) => {
  let n = 0;
  if (from === to || to - from > 9) return NaN;
  for (let i = from; i < to; i++) {
    const digit = bytes[i] - 48;
    if (digit < 0 || digit > 9) return NaN;
    n = n * 10 + digit;
  }
  return n;
};

const grow = (array, size) => {
  const bigger = new array.constructor(size);
  bigger.set(array);
  return bigger;
};

// `isStream` is for WorksheetReader. It has rules of its own for formulas, and for texts without
// characters or with white space around them. The cells where it matters it gets as text.
// `after` is the number of the row before
const readRows = (bytes, from, end, {maxRows, maxCols, filled, isStream, after = 0}) => {
  const addFilled = filled && filledCounter(filled);
  let size = Math.max(64, Math.floor((end - from) / 16));
  let cols = new Uint32Array(size);
  let types = new Uint8Array(size);
  let values = new Float64Array(size);
  let styles = new Uint32Array(size);
  const rows = [];
  const ends = [];
  const attributes = {rows: [], texts: new Texts()};
  const strings = new Texts();
  const formulas = new Texts();
  const shares = new Shares();
  const xml = [];
  let n = 0;
  let row = 0;
  let lastRow = after;
  let cellsInRow = 0;
  let i = from;

  // where the tag that starts at i ends
  const tagEnd = () => {
    const at = bytes.indexOf(GT, i);
    if (at < 0 || at >= end) throw new Refusal('cut tag');
    return at;
  };
  const closeRow = () => {
    ends.push(n);
    row = 0;
    if (maxRows && rows.length > maxRows) throw new Error(`Max row count (${maxRows}) exceeded`);
  };

  while (i < end) {
    if (bytes[i] !== LT) {
      if (!isSpace(bytes[i])) throw new Refusal('text between the tags');
      i++;
      continue;
    }
    const c1 = bytes[i + 1];
    const c2 = bytes[i + 2];

    if (c1 === 114 && c2 === 111 && bytes[i + 3] === 119) {
      // <row
      const close = tagEnd();
      const tag = bytes.latin1Slice(i + 4, close);
      checkAttributes(tag);
      if (row) throw new Refusal('a row in a row');
      const number = attributeOf(tag, 'r');
      row = number === undefined ? lastRow + 1 : +number;
      if (!(row > 0) || row !== Math.floor(row)) throw new Refusal('row without a number');
      lastRow = row;
      cellsInRow = 0;
      if (/\s(ht|hidden|s|outlineLevel|collapsed|ph|thickTop|thickBot)\s*=/.test(tag)) {
        attributes.rows.push(rows.length);
        attributes.texts.push(tag);
      }
      rows.push(row);
      if (bytes[close - 1] === SLASH) closeRow();
      i = close + 1;
      continue;
    }
    if (c1 === SLASH && c2 === 114) {
      if (!row || bytes.latin1Slice(i, i + 6) !== '</row>') throw new Refusal('unusual end of a row');
      closeRow();
      i += 6;
      continue;
    }
    if (c1 !== 99 || (c2 !== 32 && c2 !== GT && c2 !== SLASH && c2 !== 10 && c2 !== 13 && c2 !== 9) || !row) {
      throw new Refusal('unknown element in the rows');
    }

    // <c
    const start = i;
    let col = 0;
    let style = 0;
    let t = ''; // '' number, else the value of t
    i += 2;
    let seen = 0;
    let longNames = false;
    let hasMetadata = false;
    for (;;) {
      const before = i;
      while (isSpace(bytes[i])) i++;
      if (bytes[i] === GT) break;
      if (bytes[i] === SLASH) {
        if (bytes[i + 1] !== GT) throw new Refusal('unusual tag');
        break;
      }
      if (i === before) throw new Refusal('unusual attribute');
      const name = i;
      while (i < end && bytes[i] !== EQUALS && bytes[i] > 32) i++;
      const nameEnd = i;
      const quote = bytes[i + 1];
      if (bytes[i] !== EQUALS || (quote !== 34 && quote !== 39)) throw new Refusal('unusual attribute');
      i += 2;
      const valueStart = i;
      // these are short: a loop is faster than indexOf
      while (SIMPLE[bytes[i]]) i++;
      if (bytes[i] !== quote) throw new Refusal('unusual attribute');
      if (i >= end) throw new Refusal('cut attribute');
      if (nameEnd - name === 1) {
        const bit = 1 << (bytes[name] - 97);
        if (bytes[name] < 97 || bytes[name] > 122 || seen & bit) throw new Refusal('unusual attribute');
        seen |= bit;
        if (bytes[name] === 114) {
          // r
          let p = valueStart;
          while (bytes[p] >= 65 && bytes[p] <= 90) col = col * 26 + bytes[p++] - 64;
          if (toInteger(bytes, p, i) !== row || p === valueStart) throw new Refusal('unusual address');
        } else if (bytes[name] === 115) {
          // s
          style = toInteger(bytes, valueStart, i);
          if (Number.isNaN(style)) throw new Refusal('unusual style');
        } else if (bytes[name] === 116) {
          // t
          t = i - valueStart === 1 ? bytes[valueStart] : bytes.latin1Slice(valueStart, i);
        }
      } else {
        longNames = true;
        if (nameEnd - name === 2 && bytes[name] === 99 && bytes[name + 1] === 109) hasMetadata = true; // cm
      }
      i++;
    }
    if (longNames) checkAttributes(bytes.latin1Slice(start + 2, i));
    // eslint-disable-next-line no-bitwise
    if (!(seen & (1 << 17))) col = cellsInRow ? cols[n - 1] + 1 : 1;
    if (!col || col > 16384) throw new Refusal('cell without an address');

    let type = EMPTY;
    let value = 0;
    if (bytes[i] === SLASH) {
      i += 2;
    } else {
      i++;
      let known = true;
      let formula;
      let share;
      let valueFrom = 0;
      let valueTo = 0;
      let inline;
      const content = i;
      for (;;) {
        const before = i;
        while (isSpace(bytes[i])) i++;
        if (i >= end) throw new Refusal('cut cell');
        if (bytes[i] !== LT) throw new Refusal('text between the tags');
        const c = bytes[i + 1];
        const next = bytes[i + 2];
        if (isStream && i > before && before > content) {
          known = false;
        } else if (c === SLASH && next === 99 && bytes[i + 3] === GT) {
          i += 4;
          break;
        } else if (c === SLASH) {
          throw new Refusal('unusual end of a cell');
        } else if (c === 118 && (next === GT || next === 32) && !valueTo && inline === undefined) {
          // <v>
          const close = next === GT ? i + 2 : tagEnd();
          if (next !== GT) checkAttributes(bytes.latin1Slice(i + 2, close));
          const isEmpty = bytes[close - 1] === SLASH;
          valueFrom = close + 1;
          valueTo = valueFrom;
          if (isEmpty && filled) {
            i = valueFrom;
            continue;
          }
          if (isEmpty) known = false;
          while (valueTo < end && bytes[valueTo] !== LT) valueTo++;
          if (valueTo + 4 > end) throw new Refusal('cut value');
          if (bytes[valueTo + 1] !== SLASH || bytes[valueTo + 2] !== 118 || bytes[valueTo + 3] !== GT) known = false;
          else i = valueTo + 4;
        } else if (c === 102 && (next === GT || next === 32 || next === SLASH) && formula === undefined) {
          // <f>
          const close = tagEnd();
          const empty = bytes[close - 1] === SLASH;
          const tag = bytes.utf8Slice(i + 2, empty ? close - 1 : close);
          if (tag) {
            checkAttributes(tag);
            const shareType = attributeOf(tag, 't');
            share = {type: shareType, si: attributeOf(tag, 'si'), ref: attributeOf(tag, 'ref')};
          }
          if (empty) {
            formula = '';
            i = close + 1;
          } else {
            const to = bytes.indexOf(LT, close);
            if (to < 0 || to + 4 > end) throw new Refusal('cut formula');
            if (bytes[to + 1] !== SLASH || bytes[to + 2] !== 102 || bytes[to + 3] !== GT) known = false;
            formula = decode(bytes.utf8Slice(close + 1, to));
            if (known) i = to + 4;
          }
        } else if (c === 105 && next === 115 && bytes[i + 3] === GT && !valueTo && inline === undefined) {
          // <is><t>text</t></is>
          const close = bytes.indexOf('</is>', i, 'latin1');
          if (close < 0 || close > end) throw new Refusal('cut string');
          const match = /^<t(?: xml:space="preserve")?>([^<]*)<\/t>$/.exec(bytes.utf8Slice(i + 4, close));
          if (match && t === 'inlineStr' && !match[1].includes('_x')) inline = decode(match[1]);
          else known = false;
          i = close + 5;
        } else {
          known = false;
        }
        if (!known) {
          const close = bytes.indexOf('</c>', i, 'latin1');
          if (close < 0 || close >= end) throw new Refusal('cut cell');
          i = close + 4;
          break;
        }
      }

      if (isStream && ((valueFrom && valueTo === valueFrom) || inline === '')) known = false;
      const isFormula = (isStream && formula !== undefined) || formula || (share && share.type);
      const isEmptyText = valueFrom && valueTo === valueFrom && t === 'str' && isFormula;
      if (known && (valueTo > valueFrom || isEmptyText)) {
        if (t === 115 && !isFormula) {
          type = SHARED;
          value = toInteger(bytes, valueFrom, valueTo);
        } else if (t === 98) {
          type = BOOLEAN;
          const number = toInteger(bytes, valueFrom, valueTo);
          value = Number.isNaN(number) || (isStream && number > 1) ? NaN : +!!number;
        } else if (t === 'str' || t === 101) {
          type = t === 101 ? ERROR : RESULT;
          const text = decode(bytes.utf8Slice(valueFrom, valueTo));
          if (t === 'str' && hasCode(text)) known = false;
          value = strings.push(text);
        } else if (t === 'inlineStr' || t === 100 || t === 115) {
          // 100 is d, a date as text. 115 is s, but this is the result of a formula
          value = NaN;
        } else {
          type = NUMBER;
          value = toNumber(bytes, valueFrom, valueTo);
        }
        if (Number.isNaN(value)) known = false;
      } else if (known && inline) {
        type = STRING;
        if (isFormula || share || hasCode(inline)) known = false;
        else value = strings.push(inline);
      }

      if (formula && hasCode(formula)) known = false;
      // attributes that a cell without a formula keeps
      if (share && !isFormula) known = false;
      // more attributes than these: a data table, or an array that may be dynamic
      if (share && !isStream && (share.type === 'dataTable' || (hasMetadata && share.type === 'array'))) known = false;

      if (!known) {
        type = XML;
        value = xml.push(bytes.utf8Slice(start, i)) - 1;
      } else if (isFormula) {
        type |= FORMULA;
        if (share && !isStream) shares.push(formulas.length, share);
        const isShared = isStream && share && share.type === 'shared' && (share.ref || !formula);
        // see types.js
        formulas.push(isShared ? `\0${share.si || ''}\0${share.ref || ''}\0${formula}` : formula);
      }
    }

    if (n === size) {
      size *= 2;
      cols = grow(cols, size);
      types = grow(types, size);
      values = grow(values, size);
      styles = grow(styles, size);
    }
    cols[n] = col;
    types[n] = type;
    values[n] = value;
    styles[n++] = style;
    // the kind XML may turn out to be an empty cell
    if (addFilled && type !== EMPTY && type !== XML) addFilled(row, col);
    if (++cellsInRow > maxCols && maxCols) throw new Error(`Max column count (${maxCols}) exceeded`);
  }
  if (ends.length !== rows.length) throw new Refusal('cut row');

  return {rows, ends, attributes, cols, types, values, styles, count: n, strings, formulas, shares, xml};
};

const endsName = byte => isSpace(byte) || byte === GT || byte === SLASH;

// Where the first <name> starts, or -1. Not another element with a longer name
const findTag = (bytes, name) => {
  const tag = `<${name}`;
  let at = -1;
  do {
    at = bytes.indexOf(tag, at + 1, 'latin1');
  } while (at >= 0 && !endsName(bytes[at + tag.length]));
  return at;
};

// `x:` if the first <name> is <x:name>, or null
const prefixOf = (bytes, name) => {
  const tag = `:${name}`;
  for (let at = bytes.indexOf(tag, 0, 'latin1'); at >= 0; at = bytes.indexOf(tag, at + 1, 'latin1')) {
    let from = at;
    // stops at `:` too, so no byte is seen two times
    while (from > 0 && bytes[from - 1] > 32 && !'<>/:="\''.includes(String.fromCharCode(bytes[from - 1]))) from--;
    if (from < at && bytes[from - 1] === LT && endsName(bytes[at + tag.length])) {
      return bytes.latin1Slice(from, at + 1);
    }
  }
  return null;
};

// Some programs write <x:row>: gives the same XML with <row>, if there is no <name> without a prefix
const withoutPrefix = (bytes, name) => {
  if (findTag(bytes, name) >= 0) return bytes;
  const prefix = prefixOf(bytes, name);
  if (!prefix) return bytes;
  if (bytes.includes('<!')) throw new Refusal('a comment in a file with prefixes');
  const plain = Buffer.allocUnsafe(bytes.length);
  let from = 0;
  let length = 0;
  for (let at = bytes.indexOf(prefix, 0, 'latin1'); at >= 0; at = bytes.indexOf(prefix, at + 1, 'latin1')) {
    if (bytes[at - 1] === LT || (bytes[at - 1] === SLASH && bytes[at - 2] === LT)) {
      length += bytes.copy(plain, length, from, at);
      from = at + prefix.length;
    }
  }
  length += bytes.copy(plain, length, from);
  return plain.subarray(0, length);
};

const readSheet = (bytes, limits) => {
  if (bytes[0] !== LT && !(bytes[0] === 0xef && bytes[3] === LT)) throw new Refusal('not utf8');
  bytes = withoutPrefix(bytes, 'sheetData');
  const open = findTag(bytes, 'sheetData');
  if (open < 0) return {head: toText(bytes), tail: '', sheet: null};

  const from = bytes.indexOf(GT, open) + 1;
  if (!/^\s*\/?$/.test(bytes.latin1Slice(open + 10, from - 1))) throw new Refusal('unusual sheet');
  let end = from;
  let after = from;
  if (bytes[from - 2] !== SLASH) {
    end = bytes.indexOf('</sheetData>', from, 'latin1');
    if (end < 0) throw new Refusal('cut sheet');
    after = end + 12;
  }
  return {
    head: toText(bytes, 0, open),
    tail: toText(bytes, after),
    sheet: readRows(bytes, from, end, limits),
  };
};

// ExcelJS unpacks the other files only to find out if they are broken
const isUsed = name =>
  /^(_rels\/\.rels|docProps\/(app|core)\.xml|xl\/(workbook|styles)\.xml)$|xl\/(_rels\/|worksheets\/|theme\/|media\/|drawings\/|comments|tables\/|richData\/_rels\/)/.test(name);

const isSheet = name => /xl\/worksheets\/sheet(\d+)[.]xml/.test(name);
const STRINGS = 'xl/sharedStrings.xml';
const isText = name => isUsed(name) && !isSheet(name) && !name.includes('xl/media/');

// The files of the zip in order: {name, data}, {name, head, tail, sheet} for a sheet or
// {name, strings, xml} for the shared strings. With `isChanged` it has other bytes than its crc says.
// `sum` is the crc of a picture. These can be big, so nobody looks at it here: see FastZipWriter
// limits: {maxRows, maxCols, filled}. See `filledCounter` for the last one
const read = async (bytes, limits) => {
  const entries = [];
  for (const entry of zip.list(bytes, false, isText)) {
    const {name} = entry;
    // eslint-disable-next-line no-await-in-loop
    const data = await zip.unpack(entry);
    if (isSheet(name)) entries.push({name, ...readSheet(data, limits)});
    else if (name === STRINGS) entries.push({name, ...readAllStrings(withoutPrefix(data, 'si'), limits.piece)});
    else entries.push({name, data: isUsed(name) ? data : null});
    if (name.includes('xl/media/')) entries[entries.length - 1].sum = entry.crc || undefined;
    else if (zip.isChanged(data, entry.crc)) entries[entries.length - 1].isChanged = true;
  }
  return entries;
};

module.exports = {read, readRows, readStrings, prefixOf};
