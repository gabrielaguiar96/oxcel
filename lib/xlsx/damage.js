/* eslint-disable max-classes-per-file */
// What is wrong with the parts of a file. Without some of them there is no data, or the data would be
// other data: then the file does not open, and the error says which part it is. All others are only a
// warning, and the workbook has what could be read.
const RelType = require('./rel-type');
const lazy = require('../utils/lazy')({
  StylesXform: () => require('./xform/style/styles-xform'),
  Limits: () => require('../engine/limits'),
  AboutCells: () => require('./keep/about-cells'),
});

const BOOK = 'xl/workbook.xml';
const BOOK_RELS = 'xl/_rels/workbook.xml.rels';
const STRINGS = 'xl/sharedStrings.xml';
const STYLES = 'xl/styles.xml';
const RELS = '_rels/.rels';
const TYPES = '[Content_Types].xml';
// nobody reads it: Excel makes another one
const CALC_CHAIN = 'xl/calcChain.xml';

const MISSING = 'is missing';

// the first element of each part that is read
const ROOTS = [
  [/^xl\/workbook\.xml$/, /^workbook$/],
  [/^xl\/worksheets\/sheet\d+\.xml$/, /^worksheet$/],
  [/^xl\/sharedStrings\.xml$/, /^sst$/],
  [/^xl\/styles\.xml$/, /^styleSheet$/],
  [/_rels\/[^/]*\.rels$/, /^Relationships$/],
  [/^\[Content_Types\]\.xml$/, /^Types$/],
  [/^xl\/drawings\/[a-zA-Z0-9]+\.xml$/, /^(?:wsDr|userShapes)$/],
  [/^xl\/comments\d+\.xml$/, /^comments$/],
  [/^xl\/tables\/table\d+\.xml$/, /^table$/],
  [/^xl\/drawings\/vmlDrawing\d+\.vml$/, /^xml$/],
  [/^xl\/theme\/[a-zA-Z0-9]+\.xml$/, /^(?:theme|themeOverride)$/],
  [/^docProps\/core\.xml$/, /^coreProperties$/],
  [/^docProps\/(?:app|custom)\.xml$/, /^Properties$/],
  [/^xl\/charts\/chart\d+\.xml$/, /^chartSpace$/],
  [/^xl\/metadata\.xml$/, /^metadata$/],
  [/^xl\/richData\/rdrichvalue\.xml$/, /^rvData$/],
  [/^xl\/richData\/rdrichvaluestructure\.xml$/, /^rvStructures$/],
  [/^xl\/richData\/richValueRel\.xml$/, /^richValueRels$/],
  [/^xl\/chartsheets\/sheet\d+\.xml$/, /^chartsheet$/],
];

// what comes before the first element, and how it ends
const BEFORE = [
  ['<?', '?>'],
  ['<!--', '-->'],
  ['<!', '>'],
];

// a space, < > or /
const isEnd = c =>
  c === 62 ||
  c === 32 ||
  c === 60 ||
  c === 47 ||
  (c >= 9 && c <= 13) ||
  (c >= 0xa0 && /\s/.test(String.fromCharCode(c)));

// The name of the first element with its prefix, or undefined if there is none
const rootOf = text => {
  let at = 0;
  for (;;) {
    while (at < text.length && (text.charCodeAt(at) <= 32 || text[at] === '\uFEFF')) at++;
    // eslint-disable-next-line no-loop-func
    const [, end] = BEFORE.find(([start]) => text.startsWith(start, at)) || [];
    if (!end) break;
    let next = text.indexOf(end, at);
    // a doctype with something in it
    if (end === '>' && next > 0 && text.slice(at, next).includes('[')) {
      const inner = text.indexOf(']', at);
      next = inner < 0 ? -1 : text.indexOf('>', inner);
    }
    if (next < 0) return undefined;
    at = next + end.length;
  }
  if (text.charCodeAt(at) !== 60) return undefined;
  const most = Math.min(text.length, at + 200);
  let to = at + 1;
  while (to < most && !isEnd(text.charCodeAt(to))) to++;
  return to > at + 1 ? {name: text.slice(at + 1, to), at} : undefined;
};

// true if `text` has the end of the element after its start. A text or a Buffer
const isClosed = (text, {name, at}) => {
  for (let end = text.lastIndexOf(`</${name}`); end > at; end = text.lastIndexOf(`</${name}`, end - 1)) {
    const next = text.slice(end + name.length + 2, end + name.length + 3).toString();
    // not the end of another one with a longer name
    if (/^[\s>]/.test(next)) return true;
  }
  return false;
};

// name of a part, and the same without its number => how its first element is called. Most files have the same
// parts, and a file may have many sheets
const roots = new Map();
const MOST_ROOTS = 1000;

const rootFor = part => {
  const kind = part.replace(/\d+(?=\.\w+(?:\.rels)?$)/, '1');
  let known = roots.get(kind);
  if (known === undefined) {
    [, known = null] = ROOTS.find(([parts]) => parts.test(part)) || [];
    if (roots.size < MOST_ROOTS) roots.set(kind, known);
  }
  if (roots.size < MOST_ROOTS / 2) roots.set(part, known);
  return known;
};

const isKnown = (part, {name}) => {
  let known = roots.get(part);
  if (known === undefined) known = rootFor(part);
  return !known || known.test(name.slice(name.lastIndexOf(':') + 1));
};

// What is wrong with the text of a part, or undefined. It looks only at both ends, so that it takes no
// time. A parser finds the rest
const problemOf = (name, text) => {
  const root = rootOf(text);
  if (!root) return text.trim() ? 'is not XML' : 'is empty';
  if (!isKnown(name, root)) return 'has something else in it';
  if (isClosed(text, root)) return undefined;
  // an element that is closed at once
  return text.trimEnd().endsWith('/>') && text.indexOf('>', root.at) === text.lastIndexOf('>')
    ? undefined
    : 'ends too early';
};

// The same for the bytes of a part that is kept as it is. It may be big, so only its start becomes text
const HEAD = 4096;
const problemOfBytes = (name, bytes) => {
  if (!bytes.length) return 'is empty';
  // UTF-16
  if (bytes[0] >= 0xfe || !bytes[0] || !bytes[1]) return undefined;
  const root = rootOf(bytes.toString('utf8', 0, HEAD));
  // with a very long comment at the start
  if (!root && bytes.length > HEAD) return undefined;
  if (root && isKnown(name, root) && isClosed(bytes, root)) return undefined;
  return problemOf(name, bytes.toString());
};

const isInternal = error => error instanceof TypeError || error instanceof ReferenceError;

const errorOf = (name, problem, cause) => {
  // the words of the parser say the place
  const more = cause && !isInternal(cause) ? ` (${cause.message})` : '';
  const error = new Error(`The file is damaged: ${name} ${problem}${more}`);
  error.part = name;
  if (cause) error.cause = cause;
  return error;
};

const WRONG_SUM = 'is not what was written: its checksum is wrong';

class Damage {
  // `isThorough` is the option `checkParts`: to look at all of the big parts too
  constructor(isThorough = false) {
    this.isThorough = isThorough;
    this.parts = new Map();
    // What the workbook says and the file does not have: [{worksheet, message, isLink}]. All but a link are
    // about cells
    this.others = [];
    // what else is lost: [key of a message in keep/warnings.js, worksheet, count]
    this.lost = [];
    // Parts whose crc says that they had other bytes. All of what they say now is still read and kept
    this.changed = new Set();
    // The name that a part has in the file. See part-names.js
    this.original = name => name;
    // the rels that part-names.js has parsed already
    this.parsed = new Map();
  }

  // `cause` is an error of the parser
  add(name, problem, cause) {
    const known = this.parts.get(name);
    if (known) known.cause = known.cause || cause;
    else this.parts.set(name, {problem, cause});
  }

  // Remembers what is wrong with a part. An error that is not about the part goes on
  fail(name, error) {
    if (lazy.Limits.isLimit(error) || error.part) throw error;
    this.add(name, 'cannot be read', error);
  }

  look(name, text) {
    const problem = problemOf(name, text);
    if (problem) this.add(name, problem);
  }

  // the same for a part that a parser has read to its end. `root` is the name of its first element
  lookAtRoot(name, root) {
    if (!isKnown(name, {name: root})) this.add(name, 'has something else in it');
  }

  lookAt(name, bytes) {
    const problem = problemOfBytes(name, bytes);
    if (problem) this.add(name, problem);
    return !problem;
  }

  has(name) {
    return this.parts.has(name);
  }

  // The error for a part that must be there
  errorOf(name, usual = MISSING) {
    const {problem = usual, cause} = this.parts.get(name) || {};
    return this.newError(name, problem, cause);
  }

  newError(name, problem, cause) {
    return errorOf(this.original(name), problem, cause);
  }

  // The styles of a file without them. Without its style a date is a number, so nobody may miss this
  withoutStyles() {
    const {problem = MISSING} = this.parts.get(STYLES) || {};
    const styles = lazy.StylesXform.orEmpty();
    styles.getStyleModel = id => {
      if (!(id > 0)) return null;
      if (problem !== MISSING) throw this.errorOf(STYLES);
      this.add(STYLES, MISSING);
      return null;
    };
    return styles;
  }

  // For the readers of a stream. The error of a parser gets the name of the part, and no other one
  nameOf(name, error) {
    const isOfParser = isInternal(error) || /^(?:\d+:\d+: |Unexpected xml node)/.test(error.message);
    return isOfParser && !error.part ? this.newError(name, 'cannot be read', error) : error;
  }

  // `count` formulas of a sheet have no text. `how` is a key of keep/warnings.js
  loseFormulas(how, worksheet, count = 1) {
    const isIt = item => !!item && item[0] === how && item[1] === worksheet;
    // the cells of a sheet come one after the other
    const last = this.lost[this.lost.length - 1];
    const known = isIt(last) ? last : this.lost.find(isIt);
    if (known) known[2] += count;
    else this.lost.push([how, worksheet, count]);
  }

  // Adds a warning for each part. `sheetOf` gives the name of the sheet that uses it
  warn(warnings, sheetOf) {
    const add = (worksheet, message, isAboutCells) => {
      const warning = {feature: 'parts', ...(worksheet !== undefined && {worksheet}), count: 1, message};
      warnings.list.push(isAboutCells ? lazy.AboutCells.mark(warning) : warning);
    };
    const hasCells = name => lazy.AboutCells.hasCells(name);
    this.parts.forEach(({problem}, name) =>
      add(sheetOf(name), `${this.original(name)} ${problem}, so the workbook may not have all of it`, hasCells(name))
    );
    this.changed.forEach(name => {
      if (this.parts.has(name) || name === CALC_CHAIN) return;
      add(sheetOf(name), `${this.original(name)} ${WRONG_SUM}, so a value in it may be another one`, hasCells(name));
    });
    this.others.forEach(({worksheet, message, isLink}) => add(worksheet, message, !isLink));
    this.lost.forEach(item => warnings.add(...item));
  }
}

// The shared strings of a file that may not have all of them. A cell without its text is an error. The
// result of a formula is not, because Excel calculates it again
class CheckedStrings {
  constructor(strings, damage) {
    this.strings = strings;
    this.damage = damage;
    this.hasPhonetics = strings && strings.hasPhonetics;
  }

  getString(index, isResult) {
    const value = this.strings && this.strings.getString(index);
    if (value !== undefined) return value;
    if (isResult) {
      this.damage.add(STRINGS, this.strings ? 'has no text for some cells' : MISSING);
      return undefined;
    }
    throw this.damage.errorOf(STRINGS, this.strings ? `has no text with the number ${index}` : undefined);
  }
}

// the parts whose loss nobody else sees
const OF_SHEETS = [RelType.Comments, RelType.VmlDrawing, RelType.Table, RelType.Drawing];

const OF_BOOK = [
  RelType.SharedStrings,
  RelType.Styles,
  RelType.Theme,
  RelType.CoreProperties,
  RelType.ExtenderProperties,
];

// the parts that ExcelJS reads
const READ = [
  /^(?:_rels\/\.rels|docProps\/(?:app|core)\.xml|xl\/(?:workbook|styles|sharedStrings)\.xml)$/,
  /^xl\/(?:_rels\/workbook\.xml\.rels|theme\/[a-zA-Z0-9]+\.xml|comments\d+\.xml|tables\/table\d+\.xml)$/,
  /^xl\/worksheets\/(?:sheet\d+\.xml|_rels\/sheet\d+\.xml\.rels)$/,
  /^xl\/drawings\/(?:[a-zA-Z0-9]+\.xml|_rels\/[a-zA-Z0-9]+\.xml\.rels|vmlDrawing\d+\.vml)$/,
];
const isRead = name => READ.some(part => part.test(name));

module.exports = {
  WRONG_SUM,
  Damage,
  CheckedStrings,
  isRead,
  OF_SHEETS,
  OF_BOOK,
  BOOK,
  BOOK_RELS,
  RELS,
  STRINGS,
  STYLES,
  TYPES,
};
