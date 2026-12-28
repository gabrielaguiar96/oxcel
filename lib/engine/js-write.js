// The JavaScript engine: packed sheets to xlsx. The XML is the same, byte for byte, as the XML
// that ExcelJS writes.
const colCache = require('../utils/col-cache');
const {xmlEncode, escapeCodes, isSpaced} = require('../utils/utils');
const {withoutRepeats} = require('./texts');
const zip = require('./zip');
const {EMPTY, NUMBER, SHARED, BOOLEAN, XML, RESULT, FORMULA, ownColumns} = require('./types');

const CHUNK = 1 << 19;

// collects text in buffers of about CHUNK characters
class Chunks {
  constructor() {
    this.buffers = [];
    this.text = '';
  }

  flush() {
    if (this.text) this.buffers.push(Buffer.from(this.text));
    this.text = '';
  }
}

const element = (tag, text) =>
  `<${tag}${isSpaced(text) ? ' xml:space="preserve"' : ''}>${xmlEncode(escapeCodes(text))}</${tag}>`;

const renderSheet = (chunks, {head, tail, sheet: packed}) => {
  const sheet = ownColumns(packed);
  const {rows, ends, spans, attributes, cols, types, values, styles, xml, strings, formulas} = sheet;
  let text = head;
  let attribute = 0;
  let i = 0;
  let formula = 0;
  const opens = [];
  for (let r = 0; r < rows.length; r++) {
    const number = rows[r];
    let before = '';
    let middle = '';
    let after = '';
    if (attribute < attributes.length && attributes[attribute].row === r) {
      ({before, middle, after} = attributes[attribute++]);
    }
    text += `<row r="${number}"${before}`;
    if (spans[r * 2]) text += ` spans="${spans[r * 2]}:${spans[r * 2 + 1]}"`;
    text += `${middle} x14ac:dyDescent="0.25"${after}`;

    let open = true;
    for (const end = ends[r]; i < end; i++) {
      const type = types[i];
      const value = values[i];
      if (type === XML) {
        if (!xml[value]) continue;
        text += open ? `>${xml[value]}` : xml[value];
        open = false;
        continue;
      }
      if (open) {
        text += '>';
        open = false;
      }
      const col = cols[i];
      text += (opens[col] || (opens[col] = `<c r="${colCache.n2l(col)}`)) + number;
      text += styles[i] ? `" s="${styles[i]}"` : '"';
      if (type === SHARED) text += ` t="s"><v>${value}</v></c>`;
      else if (type === NUMBER) text += `><v>${value}</v></c>`;
      else if (type === EMPTY) text += '/>';
      else if (type === BOOLEAN) text += ` t="b"><v>${value}</v></c>`;
      else if (type === RESULT) text += ` t="str">${element('v', strings[value])}</c>`;
      else {
        const f = element('f', formulas[formula++]);
        const result = type - FORMULA;
        if (result === NUMBER) text += `>${f}<v>${value}</v></c>`;
        else if (result === EMPTY) text += `>${f}</c>`;
        else if (result === BOOLEAN) text += ` t="b">${f}<v>${value}</v></c>`;
        else text += ` t="str">${f}${element('v', strings[value])}</c>`;
      }
    }
    text += open ? '/>' : '</row>';

    if (text.length > CHUNK) {
      chunks.text = text;
      chunks.flush();
      text = '';
    }
  }
  chunks.text = text + tail;
};

const renderStrings = (chunks, {count, list, rich}) => {
  let text =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${count}" uniqueCount="${list.length}">`;
  for (let i = 0; i < list.length; i++) {
    const string = list[i];
    if (string === null) text += rich.get(i);
    else if (/^\s|\n|\s$/.test(string)) {
      text += `<si><t xml:space="preserve">${xmlEncode(escapeCodes(string))}</t></si>`;
    } else text += `<si><t>${xmlEncode(escapeCodes(string))}</t></si>`;
    if (text.length > CHUNK) {
      chunks.text = text;
      chunks.flush();
      text = '';
    }
  }
  chunks.text = `${text}</sst>`;
};

const render = data => {
  if (Buffer.isBuffer(data)) return [data];
  const chunks = new Chunks();
  if (typeof data === 'string') chunks.text = data;
  else if (data.sheet) renderSheet(chunks, data);
  else renderStrings(chunks, data.strings);
  chunks.flush();
  return chunks.buffers.length ? chunks.buffers : [Buffer.alloc(0)];
};

// parts: [{name, data}], data is a string, a Buffer, {head, tail, sheet} or {strings}
const write = async (parts, level) => {
  const entries = [];
  for (const {name, data} of withoutRepeats(parts)) {
    // start now, so that the text of this part can go away
    entries.push(zip.pack(name, render(data), level));
  }
  return zip.build(await Promise.all(entries));
};

const piece = async ({data}, packing, isLast) => {
  const buffers = render(data);
  const last = buffers.length - 1;
  return zip.joinPieces(
    await Promise.all(buffers.map((buffer, i) => zip.packPiece(buffer, packing, isLast && i === last)))
  );
};

module.exports = {write, piece};
