// The formulas: those of Excel, and OpenFormula, that an .ods has. ODF 1.3, part 4
const {MAX_ROW, MAX_COLUMN} = require('../utils/shared-formula');
const colCache = require('../utils/col-cache');
const {LETTER, LETTER_OR_DIGIT, PLAIN_NAME} = require('../utils/letters');

// A formula that cannot be one of the other kind. Its cell keeps the last result
class UnknownFormula extends Error {}
const unknown = what => {
  throw new UnknownFormula(what);
};

const ERROR = /#(?:N\/A|REF!|NAME\?|VALUE!|NUM!|NULL!|DIV\/0!)/iy;
const TEXT = /"(?:[^"]|"")*"/y;
const QUOTED = /'(?:[^']|'')*'/y;
const WORD = new RegExp(`[${LETTER}_\\\\][${LETTER_OR_DIGIT}_.\\\\?]*`, 'uy');
const ONLY_LETTERS = new RegExp(`^[${LETTER_OR_DIGIT}_]+$`, 'u');
const OWN_NAME = new RegExp(
  `\\$(?:'(?:[^']|'')+'|[${LETTER_OR_DIGIT}_]+)\\.[${LETTER}_][${LETTER_OR_DIGIT}_.]*`,
  'uy'
);
const NUMBER = /\d+(?:\.\d*)?(?:e[-+]?\d+)?|\.\d+(?:e[-+]?\d+)?/iy;

const matchAt = (rx, text, at) => {
  rx.lastIndex = at;
  const match = rx.exec(text);
  return match ? match[0] : undefined;
};

// ---------------------------------------------------------------------------------------------
// The names of the functions

const LEGACY = ['CHIDIST', 'CHIINV', 'CHITEST', 'FDIST', 'FINV', 'NORMSDIST', 'NORMSINV'];
// the names of ODF that Excel has since 2010 or later
const NEWER = (
  'ACOT ACOTH ARABIC BASE BITAND BITLSHIFT BITOR BITRSHIFT BITXOR COMBINA COT COTH CSC CSCH DAYS DECIMAL ERF.PRECISE ERFC.PRECISE ' +
  'FILTERXML GAMMA GAUSS IFNA IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOWEEKNUM MUNIT NUMBERVALUE ' +
  'PDURATION PERMUTATIONA PHI RRI SEC SECH SHEET SHEETS UNICHAR UNICODE WEBSERVICE XOR ENCODEURL'
).split(' ');
// ODF, and Excel
const RENAMED = [
  ['B', '_xlfn.BINOM.DIST.RANGE'],
  ['CHISQDIST', '_xlfn.CHISQ.DIST'],
  ['CHISQINV', '_xlfn.CHISQ.INV'],
  ['FDIST', '_xlfn.F.DIST'],
  ['FINV', '_xlfn.F.INV'],
  ['FORMULA', '_xlfn.FORMULATEXT'],
  ['SKEWP', '_xlfn.SKEW.P'],
  ['COM.MICROSOFT.CEILING', 'CEILING'],
  ['COM.MICROSOFT.FLOOR', 'FLOOR'],
  ['COM.MICROSOFT.FILTER', '_xlfn._xlws.FILTER'],
  ['COM.MICROSOFT.SORT', '_xlfn._xlws.SORT'],
  ...LEGACY.map(name => [`LEGACY.${name}`, name]),
  ...NEWER.map(name => [name, `_xlfn.${name}`]),
];
const TO_EXCEL = new Map([
  ...RENAMED,
  // those of Excel have another sign for the numbers below zero, and take no third argument
  ['CEILING', '_xlfn.CEILING.MATH'],
  ['FLOOR', '_xlfn.FLOOR.MATH'],
]);
const TO_OPEN = new Map(
  RENAMED.map(([open, excel]) => [excel.replace(/^(?:_xlfn\.|_xlws\.)+/, ''), open])
);

// only LibreOffice has these
const OF_OTHERS = /^(?:ORG|COM\.SUN)\./;
const excelName = name => {
  const upper = name.toUpperCase();
  if (OF_OTHERS.test(upper)) unknown('a function');
  return TO_EXCEL.get(upper) || upper.replace(/^COM\.MICROSOFT\./, '_xlfn.');
};
const openName = name => {
  const upper = name.toUpperCase();
  const own = upper.replace(/^(?:_xlfn\.|_xlws\.)+/i, '');
  if (own === 'SINGLE' || own === 'ANCHORARRAY') unknown('a function of dynamic arrays');
  return TO_OPEN.get(own) || (own === upper ? upper : `COM.MICROSOFT.${own}`);
};

// ---------------------------------------------------------------------------------------------
// The names of the sheets

const isPlainName = name =>
  PLAIN_NAME.test(name) && !/^(?:[a-z]{1,3}\d+|r\d*c?\d*|c\d*|true|false)$/i.test(name);
const excelSheet = name => (isPlainName(name) ? name : `'${name.replace(/'/g, '\'\'')}'`);
const openSheet = name =>
  ONLY_LETTERS.test(name) && !/^\d/.test(name) ? name : `'${name.replace(/'/g, '\'\'')}'`;
const bare = name => {
  const own = name.replace(/^\$/, '');
  return own[0] === '\'' ? own.slice(1, -1).replace(/''/g, '\'') : own;
};

// A name that is a cell in Excel, which has more columns than the other programs had: MIN1 becomes _MIN1
const excelWord = name => {
  const [, letters, digits] = /^([a-z]{1,3})0*([1-9]\d{0,6})$/i.exec(name) || [];
  const isCell = letters && colCache.l2n(letters.toUpperCase()) <= MAX_COLUMN && digits <= MAX_ROW;
  return isCell || /^(?:r\d*(?:c\d*)?|c\d*)$/i.test(name) ? `_${name}` : name;
};

// ---------------------------------------------------------------------------------------------
// OpenFormula to Excel

const CELL = /^(\$?)([a-z]{0,3})(\$?)(\d{0,7})$/i;
const cellOf = text => {
  const [, colDollar, letters, rowDollar, digits] = CELL.exec(text) || unknown('a place');
  if (!letters && !digits) unknown('a place');
  // $1 is a row, and its $ is before the letters that it does not have
  if (!letters) return {rowDollar: colDollar || rowDollar, row: +digits};
  const col = colCache.l2n(letters.toUpperCase());
  if (col > MAX_COLUMN || digits > MAX_ROW) unknown('a place out of the sheet');
  return {
    colDollar,
    col,
    letters: letters.toUpperCase(),
    rowDollar,
    row: digits ? +digits : undefined,
  };
};
const cellText = ({colDollar = '', letters = '', rowDollar = '', row = ''}) =>
  `${colDollar}${letters}${rowDollar}${row}`;

// the places of `mark` in a text, out of the names in quotes
const splitAt = (text, mark) => {
  const parts = [''];
  let isQuoted = false;
  for (const char of text) {
    if (char === '\'') isQuoted = !isQuoted;
    if (char === mark && !isQuoted) parts.push('');
    else parts[parts.length - 1] += char;
  }
  return parts;
};

// `$Sheet.A1` => {sheet, cell}
const placeOf = (text, rename) => {
  if (/#REF!/i.test(text)) return {isLost: true};
  if (splitAt(text, '#').length > 1) unknown('another file');
  const parts = splitAt(text, '.');
  const cell = parts.pop();
  const sheet = parts.join('.');
  return {sheet: sheet ? rename(bare(sheet)) : undefined, ...cellOf(cell)};
};

const same = name => name;

// The inside of [...], or an address of an attribute like table:cell-range-address. `rename` gives the name that a sheet
// has here
const excelReference = (text, rename = same) => {
  const [first, end] = splitAt(text, ':').map(part => placeOf(part, rename));
  // the same cell in some sheets
  const isOne =
    end &&
    first.row === end.row &&
    first.col === end.col &&
    end.sheet !== undefined &&
    end.sheet !== first.sheet;
  const last = isOne ? {...end, isOne} : end;
  if (first.isLost || (last && last.isLost)) return '#REF!';
  const {sheet} = first;
  const other = last && last.sheet !== undefined && last.sheet !== sheet ? last.sheet : undefined;
  let prefix = '';
  if (other !== undefined && sheet !== undefined) {
    prefix =
      isPlainName(sheet) && isPlainName(other)
        ? `${sheet}:${other}!`
        : `'${[sheet, other].map(name => name.replace(/'/g, '\'\'')).join(':')}'!`;
  } else if (sheet !== undefined) {
    prefix = `${excelSheet(sheet)}!`;
  }
  if (!last || (last.isOne && first.row && first.col))
    return first.row && first.col
      ? prefix + cellText(first)
      : `${prefix}${cellText(first)}:${cellText(first)}`;
  // all of the rows or of the columns
  if (first.row === 1 && last.row === MAX_ROW) {
    return `${prefix}${first.colDollar}${first.letters}:${last.colDollar}${last.letters}`;
  }
  // 1024 columns are all that LibreOffice had before
  if (first.col === 1 && (last.col === MAX_COLUMN || last.col === 1024)) {
    return `${prefix}${first.rowDollar}${first.row}:${last.rowDollar}${last.row}`;
  }
  return `${prefix}${cellText(first)}:${cellText(last)}`;
};

// The same as numbers: {sheet, top, left, bottom, right}
const areaOf = (text, rename = same) => {
  const [first, last = first] = splitAt(text, ':').map(part => placeOf(part, rename));
  if (first.isLost || last.isLost) unknown('a place');
  const [top, bottom] = [first.row || 1, last.row || MAX_ROW];
  const [left, right] = [first.col || 1, last.col || MAX_COLUMN];
  return {
    sheet: first.sheet,
    top: Math.min(top, bottom),
    left: Math.min(left, right),
    bottom: Math.max(top, bottom),
    right: Math.max(left, right),
  };
};

// how many there are in the () after `at`
const countArguments = (formula, at) => {
  let depth = 0;
  let count = 1;
  for (let i = at; i < formula.length; i++) {
    if (formula[i] === '"') i = Math.max(i, formula.indexOf('"', i + 1));
    else if (formula[i] === '(') depth++;
    else if (formula[i] === ')' && !--depth) break;
    else if (formula[i] === ';' && depth === 1) count++;
  }
  return count;
};

// `text` has a prefix, like of:=. Gives the formula without the =, or throws an UnknownFormula
const toExcel = (text, rename = same) => {
  const [start, prefix = ''] = /^(?:([a-z][\w.]*):)?=?/i.exec(text);
  let formula = text.slice(start.length);
  // {=...} is one of a matrix, that the cell says too
  if (prefix === 'msoxl') return formula;
  if (prefix && prefix !== 'of' && prefix !== 'oooc') unknown('another kind of formula');
  let result = '';
  let braces = 0;
  formula = formula.trim();
  for (let at = 0; at < formula.length; ) {
    const char = formula[at];
    let part = char;
    let made;
    if (char === '"') {
      part = matchAt(TEXT, formula, at) || unknown('a text without an end');
    } else if (char === '\'') {
      part = matchAt(QUOTED, formula, at) || unknown('a name without an end');
      // a label of a row or a column
      unknown('a label');
    } else if (char === '[') {
      let end = at + 1;
      let isQuoted = false;
      while (end < formula.length && (isQuoted || formula[end] !== ']'))
        if (formula[end++] === '\'') isQuoted = !isQuoted;
      if (end === formula.length) unknown('a reference without an end');
      part = formula.slice(at, end + 1);
      made = excelReference(part.slice(1, -1), rename);
    } else if (char === '{') {
      braces++;
    } else if (char === '}') {
      braces--;
    } else if (char === ';') {
      made = ',';
    } else if (char === '|') {
      made = braces ? ';' : unknown('an operator');
    } else if (char === '~') {
      made = ',';
    } else if (char === '!') {
      // the two between two references
      const isDouble = formula[at + 1] === '!';
      if (isDouble) unknown('an operator');
      made = ' ';
    } else if (char === '#') {
      part = matchAt(ERROR, formula, at) || unknown('an error');
    } else if (char === '$' && matchAt(OWN_NAME, formula, at)) {
      // a name of one sheet
      part = matchAt(OWN_NAME, formula, at);
      const [sheet, ...name] = splitAt(part, '.');
      made = `${excelSheet(rename(bare(sheet)))}!${name.join('.')}`;
    } else {
      const word = matchAt(WORD, formula, at) || matchAt(NUMBER, formula, at);
      if (word) {
        part = word;
        const isFunction =
          /^\s*\(/.test(formula.slice(at + word.length, at + word.length + 20)) &&
          !/^[\d.]/.test(word);
        const isTruth =
          /^(?:true|false)$/i.test(word) && formula.startsWith('()', at + word.length);
        if (isTruth) {
          made = word.toUpperCase();
          part = `${word}()`;
        } else if (isFunction) {
          made =
            word.toUpperCase() === 'LOGNORMDIST' && countArguments(formula, at + word.length) > 3
              ? '_xlfn.LOGNORM.DIST'
              : excelName(word);
        } else if (/^[a-z]/i.test(word)) {
          made = excelWord(word);
        }
      }
    }
    result += made === undefined ? part : made;
    at += part.length;
  }
  return result;
};

// ---------------------------------------------------------------------------------------------
// Excel to OpenFormula

const SHEETS = new RegExp(
  `(?:'((?:[^']|'')+)'|((?:\\[\\d+\\])?[${LETTER_OR_DIGIT}_.\\\\?]+(?::[${LETTER_OR_DIGIT}_.\\\\?]+)?))!`,
  'uy'
);
const END = '(\\$?[a-z]{1,3}\\$?[1-9]\\d{0,6}|\\$?[a-z]{1,3}|\\$?[1-9]\\d{0,6})';
const AREA = new RegExp(`${END}:${END}(?![${LETTER_OR_DIGIT}_.(!])`, 'iuy');
const SINGLE = new RegExp(`\\$?[a-z]{1,3}\\$?[1-9]\\d{0,6}(?![${LETTER_OR_DIGIT}_.(!])`, 'iuy');

const inSheet = cell => (cell.col || 0) <= MAX_COLUMN && (cell.row || 0) <= MAX_ROW;
const openCell = (sheet, cell) =>
  `${sheet === undefined ? '' : `$${openSheet(sheet)}`}.${cellText(cell)}`;
// [.A1:.B2], or without the brackets for an attribute
const openRange = (sheet, first, last, otherSheet = sheet) => {
  if (!last) return openCell(sheet, first);
  if (!first.letters) {
    first = {colDollar: first.rowDollar, letters: 'A', ...first};
    last = {colDollar: last.rowDollar, letters: 'XFD', ...last};
  } else if (!first.row) {
    first = {...first, rowDollar: first.colDollar, row: 1};
    last = {...last, rowDollar: last.colDollar, row: MAX_ROW};
  }
  return `${openCell(sheet, first)}:${openCell(
    otherSheet === sheet ? undefined : otherSheet,
    last
  )}`;
};

// the end of [...] with others in it, from `at`
const endOfBrackets = (formula, at) => {
  let depth = 0;
  for (; at < formula.length; at++) {
    if (formula[at] === '\'') at++;
    else if (formula[at] === '[') depth++;
    else if (formula[at] === ']' && !--depth) return at + 1;
  }
  return unknown('a reference without an end');
};

// `Items[[#Totals],[a]:[b]]` as a range. `table` has {sheet, top, left, bottom, right, hasHeader, hasTotals, columns}
const tableRange = (table, inside, row) => {
  const items = [];
  let columns = inside;
  const own = inside.trim();
  if (/^\[/.test(own) || /^@/.test(own)) {
    columns = '';
    const rest = own.replace(/^@/, () => {
      items.push('#this row');
      return '';
    });
    if (/^\[/.test(rest)) {
      rest.replace(/\[((?:[^'\]]|'.)*)\]/g, (all, name) => {
        if (name[0] === '#') items.push(name.toLowerCase());
        else columns += `${columns ? '\n' : ''}${name}`;
        return '';
      });
    } else {
      columns = rest;
    }
  } else if (own[0] === '#') {
    items.push(own.toLowerCase());
    columns = '';
  }
  const names = columns
    ? columns.split('\n').map(name => name.replace(/'(.)/g, '$1').toLowerCase())
    : [];
  const places = names.map(name =>
    table.columns.findIndex(column => column.toLowerCase() === name)
  );
  if (places.includes(-1) || places.length > 2) unknown('a column of a table');
  let {top, bottom} = table;
  const [dataTop, dataBottom] = [
    top + (table.hasHeader ? 1 : 0),
    bottom - (table.hasTotals ? 1 : 0),
  ];
  const has = item => items.includes(item);
  if (has('#this row')) {
    if (!(row >= dataTop && row <= dataBottom)) unknown('a row out of the table');
    top = row;
    bottom = row;
  } else if (!has('#all')) {
    const isData = has('#data') || !items.length;
    [top, bottom] = isData ? [dataTop, dataBottom] : [table.bottom, table.top];
    if (has('#headers')) ({top} = table);
    if (has('#totals')) ({bottom} = table);
  }
  const left = table.left + (places.length ? Math.min(...places) : 0);
  const right = places.length ? table.left + Math.max(...places) : table.right;
  const place = (atRow, col) => ({
    colDollar: '$',
    letters: colCache.n2l(col),
    rowDollar: '$',
    row: atRow,
  });
  const isOne = top === bottom && left === right;
  return openRange(table.sheet, place(top, left), isOne ? undefined : place(bottom, right));
};

// The formula with of:= before it. `tableOf(name, row)` gives the table with this name, or the one of this row if the name
// is empty
const toOpen = (formula, {tableOf = () => undefined, row} = {}) => {
  let result = '';
  let braces = 0;
  // what each open ( is: true for one of a function
  const open = [];
  // for a space between two references
  let wasReference = false;
  for (let at = 0; at < formula.length; ) {
    const char = formula[at];
    let part = char;
    let made;
    let isReference = false;
    const sheets = matchAt(SHEETS, formula, at);
    let sheet;
    let otherSheet;
    if (sheets) {
      const name = bare(sheets.slice(0, -1));
      if (/\[/.test(name)) unknown('another file');
      [sheet, otherSheet = sheet] = name.split(':');
    }
    const from = at + (sheets ? sheets.length : 0);
    const area = matchAt(AREA, formula, from);
    const single = area ? undefined : matchAt(SINGLE, formula, from);
    if (area || single) {
      const cells = (area || single).split(':').map(cellOf);
      if (cells.every(inSheet) && (cells.length < 2 || !cells[0].letters === !cells[1].letters)) {
        part = formula.slice(at, from) + (area || single);
        if (formula[at + part.length] === '#') unknown('a range of a dynamic array');
        made = `[${
          otherSheet === sheet || cells[1]
            ? openRange(sheet, cells[0], cells[1], otherSheet)
            : `${openCell(sheet, cells[0])}:${openCell(otherSheet, cells[0])}`
        }]`;
        isReference = true;
      }
    }
    if (made === undefined && sheets) {
      if (matchAt(ERROR, formula, from)) {
        part = sheets + matchAt(ERROR, formula, from);
        made = `[$${openSheet(sheet)}.#REF!]`;
      } else {
        // a name of one sheet
        const word = matchAt(WORD, formula, from) || unknown('a name');
        part = sheets + word;
        made = `$${openSheet(sheet)}.${word}`;
      }
      isReference = true;
    } else if (made === undefined) {
      if (char === '"') {
        part = matchAt(TEXT, formula, at) || unknown('a text without an end');
      } else if (char === '{') {
        braces++;
      } else if (char === '}') {
        braces--;
      } else if (char === ',') {
        made = braces || open[open.length - 1] ? ';' : '~';
      } else if (char === ';') {
        made = braces ? '|' : unknown('an operator');
      } else if (char === '(') {
        open.push(false);
      } else if (char === ')') {
        open.pop();
        isReference = true;
      } else if (char === '#') {
        part = matchAt(ERROR, formula, at) || unknown('an error');
        if (part.toUpperCase() === '#REF!') made = '[.#REF!]';
      } else if (char === '@') {
        unknown('a function of dynamic arrays');
      } else if (/\s/.test(char)) {
        part = /^\s+/.exec(formula.slice(at))[0];
        const next = at + part.length;
        const isNext =
          [SHEETS, AREA, SINGLE].some(rx => matchAt(rx, formula, next)) || formula[next] === '(';
        if (wasReference && isNext) made = '!';
        else isReference = wasReference;
      } else if (char === '[') {
        // a row of the table where the formula is
        const end = endOfBrackets(formula, at);
        const table = tableOf('', row) || unknown('a table');
        part = formula.slice(at, end);
        made = `[${tableRange(table, part.slice(1, -1), row)}]`;
        isReference = true;
      } else {
        const word = matchAt(WORD, formula, at);
        const next = word ? formula[at + word.length] : undefined;
        if (next === '[') {
          const end = endOfBrackets(formula, at + word.length);
          part = formula.slice(at, end);
          made = `[${tableRange(
            tableOf(word) || unknown('a table'),
            formula.slice(at + word.length + 1, end - 1),
            row
          )}]`;
          isReference = true;
        } else if (next === '(') {
          part = `${word}(`;
          made = `${openName(word)}(`;
          open.push(true);
        } else if (word) {
          part = word;
          if (/^(?:true|false)$/i.test(word)) {
            made = `${word.toUpperCase()}()`;
          } else {
            const table = tableOf(word);
            if (table) made = `[${tableRange(table, '', row)}]`;
            isReference = true;
          }
        } else {
          part = matchAt(NUMBER, formula, at) || char;
        }
      }
    }
    wasReference = isReference;
    result += made === undefined ? part : made;
    at += part.length;
  }
  return `of:=${result}`;
};

module.exports = {
  UnknownFormula,
  excelWord,
  toExcel,
  toOpen,
  excelReference,
  areaOf,
  excelSheet,
  openSheet,
  openRange,
  cellOf,
  splitAt,
};
