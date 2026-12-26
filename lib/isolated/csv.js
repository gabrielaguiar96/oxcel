// What a CSV does not say about itself: its encoding and its delimiter. `workbook.csv` of ExcelJS takes
// UTF-8 and a comma for all of them
const fs = require('fs');
const {StringDecoder} = require('string_decoder');
const {TextDecoder} = require('util');

const PIECE = 256 * 1024;
// where the first line must end
const HEAD = 1024 * 1024;

const OPTIONS = ['dateFormats', 'sheetName', 'parserOptions'];
// those of fast-csv. A test compares them
const PARSER_OPTIONS = [
  'objectMode',
  'delimiter',
  'ignoreEmpty',
  'quote',
  'escape',
  'comment',
  'ltrim',
  'rtrim',
  'trim',
  'headers',
  'renameHeaders',
  'strictColumnHandling',
  'discardUnmappedColumns',
  'carriageReturn',
  'encoding',
  'maxRows',
  'skipLines',
  'skipRows',
];

const ENCODINGS = {
  utf8: 'utf8',
  'utf-8': 'utf8',
  // UTF-8 has it, and a letter that is not ASCII gives a warning
  ascii: 'utf8',
  utf16le: 'utf16le',
  'utf-16le': 'utf16le',
  ucs2: 'utf16le',
  'ucs-2': 'utf16le',
  utf16be: 'utf16be',
  'utf-16be': 'utf16be',
  latin1: 'latin1',
  binary: 'latin1',
  'iso-8859-1': 'latin1',
  'windows-1252': 'windows-1252',
  cp1252: 'windows-1252',
};
const encodingOf = name => (Object.prototype.hasOwnProperty.call(ENCODINGS, name) ? ENCODINGS[name] : undefined);

const isText = value => typeof value === 'string';

// The mistakes of the caller. The parser would say that the file is wrong
const checkOptions = csv => {
  if (csv === undefined) return;
  const check = (value, known, name) => {
    if (typeof value !== 'object' || value === null || Array.isArray(value)) throw new TypeError(`${name} must be an object`);
    const unknown = Object.keys(value).find(key => !known.includes(key));
    if (unknown === undefined) return;
    const isInner = known === OPTIONS && PARSER_OPTIONS.includes(unknown);
    throw new TypeError(`${name} has no option ${unknown}${isInner ? `. It is one of ${name}.parserOptions` : ''}`);
  };
  if (csv && csv.map) throw new TypeError('csv.map cannot go to another process, because it is a function');
  check(csv, OPTIONS, 'csv');
  if (csv.parserOptions === undefined) return;
  check(csv.parserOptions, PARSER_OPTIONS, 'csv.parserOptions');
  const {delimiter, encoding} = csv.parserOptions;
  if (delimiter !== undefined && !(isText(delimiter) && delimiter.length === 1)) {
    throw new TypeError('csv.parserOptions.delimiter must be one character');
  }
  if (encoding !== undefined && !(isText(encoding) && encodingOf(encoding.toLowerCase()))) {
    throw new TypeError(`csv.parserOptions.encoding must be one of ${[...new Set(Object.values(ENCODINGS))].join(', ')}`);
  }
};

// ---------------------------------------------------------------------------------------------
// The bytes

const BOMS = [
  ['utf8', [0xef, 0xbb, 0xbf]],
  ['utf16le', [0xff, 0xfe]],
  ['utf16be', [0xfe, 0xff]],
];

// 0x80 to 0x9f, where latin1 has nothing that one can see. The five that it does not have stay
const WINDOWS = '€\x81‚ƒ„…†‡ˆ‰Š‹Œ\x8dŽ\x8f\x90‘’“”•–—˜™š›œ\x9džŸ';

// Gives the text of the bytes that come. Without bytes, what is left
const decoder = encoding => {
  if (encoding === 'utf16be') {
    const own = new StringDecoder('utf16le');
    let half = Buffer.alloc(0);
    return bytes => {
      if (!bytes) return own.end() + (half.length ? '\ufffd' : '');
      const all = Buffer.concat([half, bytes]);
      const even = all.length - (all.length % 2);
      half = all.slice(even);
      return own.write(all.slice(0, even).swap16());
    };
  }
  const own = new StringDecoder(encoding === 'windows-1252' ? 'latin1' : encoding);
  if (encoding !== 'windows-1252') return bytes => (bytes ? own.write(bytes) : own.end());
  return bytes => (bytes ? own.write(bytes).replace(/[\x80-\x9f]/g, letter => WINDOWS[letter.charCodeAt(0) - 0x80]) : '');
};

// `source` is a path or the bytes
function* piecesOf(source, from = 0) {
  if (!isText(source)) {
    for (let at = from; at < source.length; at += PIECE) yield source.slice(at, at + PIECE);
    return;
  }
  const file = fs.openSync(source, 'r');
  try {
    for (let at = from; ; ) {
      const piece = Buffer.allocUnsafe(PIECE);
      const count = fs.readSync(file, piece, 0, PIECE, at);
      if (!count) return;
      yield piece.slice(0, count);
      at += count;
    }
  } finally {
    fs.closeSync(file);
  }
}

const headOf = source => {
  const pieces = [];
  let length = 0;
  for (const piece of piecesOf(source)) {
    pieces.push(piece);
    length += piece.length;
    if (length >= HEAD) break;
  }
  return Buffer.concat(pieces);
};

const example = encoding => `csv: {parserOptions: {encoding: '${encoding}'}}`;
const WRONG = {
  letters:
    'The text of the file is not in UTF-8, so some letters are wrong. Say the encoding that it has. ' +
    `Excel on Windows often writes ${example('windows-1252')}`,
  zeros:
    'The file has bytes that are 0, so its text is not in UTF-8. Say the encoding that it has. ' +
    `It may be ${example('utf16le')}`,
};

// What is wrong with a text that should be in UTF-8. A letter may be in two pieces
const wrongIn = (source, from) => {
  const text = new TextDecoder('utf-8', {fatal: true});
  let isWrong = false;
  for (const piece of piecesOf(source, from)) {
    if (piece.includes(0)) return WRONG.zeros;
    try {
      if (!isWrong) text.decode(piece, {stream: true});
    } catch (error) {
      isWrong = true;
    }
  }
  try {
    if (!isWrong) text.decode();
  } catch (error) {
    isWrong = true;
  }
  return isWrong ? WRONG.letters : undefined;
};

// ---------------------------------------------------------------------------------------------
// The delimiter

// a line that only Excel knows. It is no row
const SEP = /^"?sep=([^\r\n"])"?(?:\r\n|\n|\r|$)/i;

// How often each one is in a line, out of the quotes, for the lines that have something. As the parser
// does, only a quote at the start of a field is one
function* countsOf(text, {quote = '"', escape, comment, skipLines = 0}) {
  let counts = {',': 0, ';': 0, '\t': 0};
  const mark = escape === undefined || escape === null ? quote : escape;
  let line = 0;
  let isQuoted = false;
  let isStart = true;
  let hasText = false;
  let isNew = true;
  for (let i = 0; i < text.length; i++) {
    const letter = text[i];
    if (isNew && comment && letter === comment) {
      while (i < text.length && !/[\r\n]/.test(text[i])) i++;
      if (text[i] === '\r' && text[i + 1] === '\n') i++;
      continue;
    }
    isNew = false;
    if (isQuoted) {
      if (letter === mark && (text[i + 1] === quote || (mark !== quote && text[i + 1] === mark))) i++;
      else if (letter === quote) isQuoted = false;
    } else if (letter === '\n' || letter === '\r') {
      if (letter === '\r' && text[i + 1] === '\n') i++;
      if (hasText && line >= skipLines) yield counts;
      line++;
      counts = {',': 0, ';': 0, '\t': 0};
      hasText = false;
      isStart = true;
      isNew = true;
    } else {
      hasText = true;
      if (quote && isStart && letter === quote) isQuoted = true;
      if (letter in counts) {
        counts[letter]++;
        isStart = true;
      } else if (/\S/.test(letter)) isStart = false;
    }
  }
  if (hasText && line >= skipLines) yield {...counts, isEnd: true};
}

const delimiterOf = (text, options) => {
  const {',': commas, ';': semicolons, '\t': tabs} = countsOf(text, options).next().value || {};
  if (commas || !(semicolons || tabs)) return ',';
  return tabs > semicolons ? '\t' : ';';
};

const LINES = 20;
const NAMES = {';': ['semicolons', ';'], '\t': ['tabs', '\\t']};

// The one that the file may have, though its first line speaks for a comma: `10,5;20` has a number with
// a comma, and a title has nothing. Some lines have it equally often
const otherIn = (text, options, isCut) => {
  const lines = [];
  for (const counts of countsOf(text, options)) {
    // only a piece of a line
    if (counts.isEnd && isCut) break;
    if (lines.push(counts) === LINES) break;
  }
  const isSame = name => lines.every(counts => counts[name] === lines[0][name]);
  // with as many commas in each line they are a good table, and the others may be in its texts
  const hasCommas = lines.length > 1 && lines[0][','] > 0 && isSame(',');
  return Object.keys(NAMES).find(name => {
    if (hasCommas) return lines[0][name] > 0 && isSame(name);
    const seen = new Set();
    return lines.some(({[name]: count}) => count > 0 && (seen.has(count) || !seen.add(count)));
  });
};

const warningOf = other => {
  const [name, sign] = NAMES[other];
  return (
    `The columns of the file may have ${name} between them, but its first line does not say so, and it was read with commas. ` +
    `If they have, pass csv: {parserOptions: {delimiter: '${sign}'}}`
  );
};

// {encoding, delimiter, warnings, open}. `open` gives the bytes of the text in UTF-8, piece by piece
const lookAt = (source, parserOptions = {}) => {
  const head = headOf(source);
  const [bom, mark = []] = BOMS.find(([, bytes]) => bytes.every((byte, i) => head[i] === byte)) || [];
  const encoding = bom || encodingOf((parserOptions.encoding || 'utf8').toLowerCase());
  let from = mark.length;
  const wrong = encoding === 'utf8' ? wrongIn(source, from) : undefined;

  const text = decoder(encoding)(head.slice(from));
  const [line, own] = SEP.exec(text) || [''];
  // who skips a line by hand means this one
  const {headers, skipLines, skipRows, delimiter = own || delimiterOf(text, parserOptions)} = parserOptions;
  const isGuess = parserOptions.delimiter === undefined && !own && delimiter === ',';
  const other = isGuess ? otherIn(text, parserOptions, head.length >= HEAD) : undefined;
  if (!skipLines && !(skipRows && !headers)) {
    if (encoding === 'utf8') from += Buffer.byteLength(line);
    else from += line.length * (encoding.startsWith('utf16') ? 2 : 1);
  }
  return {
    encoding,
    delimiter,
    warnings: [
      ...(wrong ? [{feature: 'encoding', count: 1, message: wrong}] : []),
      ...(other ? [{feature: 'delimiter', count: 1, message: warningOf(other)}] : []),
    ],
    *open() {
      if (encoding === 'utf8') {
        yield* piecesOf(source, from);
        return;
      }
      const decode = decoder(encoding);
      for (const piece of piecesOf(source, from)) yield Buffer.from(decode(piece));
      yield Buffer.from(decode());
    },
  };
};

module.exports = {checkOptions, lookAt, piecesOf, PARSER_OPTIONS};
