// The text of a formula. The file has it as tokens in postfix order. MS-XLSB 2.5.98. An .xls has the same ones with
// other sizes, see native/src/xls_formula.rs
const {Fields} = require('./records');
const {FUNCTIONS, COMMANDS} = require('./functions');
const {PLAIN_NAME} = require('../utils/letters');

const ROWS = 0x100000;
const COLUMNS = 0x4000;
const COL_RELATIVE = 0x4000;
const ROW_RELATIVE = 0x8000;
// a call of a function by its name, which is the first argument
const BY_NAME = 255;
// Excel allows 8192 characters
const MAX_TEXT = 3 * 8192;

// There is no text for a formula with this
class UnknownFormula extends Error {}
const unknown = why => {
  throw new UnknownFormula(why);
};

const ERRORS = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
  0x2b: '#GETTING_DATA',
};
const errorOf = code => ERRORS[code] || '#VALUE!';

const letters = [];
const lettersOf = col => {
  let text = letters[col];
  if (text === undefined) {
    text = '';
    for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26))
      text = String.fromCharCode(65 + ((n - 1) % 26)) + text;
    letters[col] = text;
  }
  return text;
};
const cellOf = (row, col) => lettersOf(col) + (row + 1);
const rangeOf = ([row, lastRow, col, lastCol]) =>
  row === lastRow && col === lastCol
    ? cellOf(row, col)
    : `${cellOf(row, col)}:${cellOf(lastRow, lastCol)}`;

// A number in a formula has 15 digits
const numberOf = value =>
  Number.isFinite(value)
    ? String(Number(value.toPrecision(15))).toUpperCase()
    : unknown('a number');
const quoted = text => `"${text.replace(/"/g, '""')}"`;

// If Excel quotes the name of a sheet in a formula. One too many with quotes is no error
const isPlain = name =>
  PLAIN_NAME.test(name) && !/^(?:TRUE|FALSE|R|C|RC|[A-Z]{1,3}\d+|(?:R|C|RC)\d.*)$/i.test(name);

// `Sheet1!`, `'My sheet'!`, `First:Last!` or `[1]Sheet1!`
const prefixOf = (names, book = '') => {
  const text = `${book}${names.join(':')}`;
  return names.every(isPlain) ? `${text}!` : `'${text.replace(/'/g, "''")}'!`;
};

const OPERATORS = ['+', '-', '*', '/', '^', '&', '<', '<=', '=', '>=', '>', '<>', ' ', ',', ':'];

// the rows of a table that a formula is about
const ROW_TYPES = {
  0: [],
  1: ['#All'],
  2: ['#Headers'],
  4: ['#Data'],
  6: ['#Headers', '#Data'],
  8: ['#Totals'],
  12: ['#Data', '#Totals'],
  16: ['#This Row'],
};
const columnName = name => `[${name.replace(/['#[\]]/g, "'$&")}]`;
const tableText = (table, rowType, columns) => {
  const rows = ROW_TYPES[rowType] || unknown('rows of a table');
  if (!columns.length && rows.length < 2) return `${table}[${rows.join('')}]`;
  const parts = rows.map(row => `[${row}]`);
  if (!parts.length && columns.length === 1) return `${table}${columnName(columns[0])}`;
  if (columns.length) parts.push(columns.map(columnName).join(':'));
  return `${table}[${parts.join(',')}]`;
};

/* What the formulas of a workbook can talk about:
   sheets: their names
   names: [{name, scope}], where the scope is the number of a sheet, or -1
   books: [{kind: 'own' | 'addIn' | 'external', number, sheets, names}]
   references: [{book, first, last}] of BrtExternSheet
   tables: a Map with {name, columns} */
class Formulas {
  constructor() {
    Object.assign(this, {
      sheets: [],
      names: [],
      books: [],
      references: [],
      tables: new Map(),
      isMacro: false,
    });
  }

  // The size and the tokens, and then the size and the bytes of what the tokens need, as most records have them.
  // `anchor` is the row and the column of the cell that a relative reference counts from
  read(fields, anchor, isName) {
    const tokens = fields.slice(fields.u32());
    // a program may leave this out if it is empty
    const extra = fields.left >= 4 ? fields.slice(fields.u32()) : tokens.subarray(0, 0);
    return this.text(tokens, extra, {anchor, isName});
  }

  // `nameOf` gives the fields of a pivot table by their number
  text(tokens, extra, options) {
    return new FormulaReader(this, new Fields(tokens), new Fields(extra), options).read();
  }

  // `Sheet1!` of a reference, or undefined if the sheet is gone
  prefix(at) {
    const reference = this.references[at] || unknown('a sheet');
    const {first, last} = reference;
    const book = this.books[reference.book] || unknown('a workbook');
    if (book.kind === 'addIn') unknown('a sheet of an add-in');
    const isOwn = book.kind === 'own';
    // the whole workbook
    if (first === -2) return isOwn ? '' : `[${book.number}]!`;
    const sheets = isOwn ? this.sheets : book.sheets;
    const names = (first === last ? [first] : [first, last]).map(i => sheets[i]);
    if (names.includes(undefined)) return undefined;
    return prefixOf(names, isOwn ? '' : `[${book.number}]`);
  }

  // a name that is not of the sheet of the formula, or of another file
  nameIn(at, number) {
    const reference = this.references[at] || unknown('a sheet');
    const book = this.books[reference.book] || unknown('a workbook');
    if (book.kind === 'addIn') return book.names[number - 1] || unknown('a function of an add-in');
    if (book.kind === 'own') {
      const {name, scope} = this.names[number - 1] || unknown('a name');
      return scope < 0 ? name : `${prefixOf([this.sheets[scope]])}${name}`;
    }
    const {name, scope} = book.names[number - 1] || unknown('a name of another file');
    return `${
      scope === undefined ? `[${book.number}]!` : prefixOf([book.sheets[scope]], `[${book.number}]`)
    }${name}`;
  }
}

class FormulaReader {
  constructor(context, tokens, extra, {anchor = [0, 0], isName = false, nameOf} = {}) {
    Object.assign(this, {context, tokens, extra, anchor, isName, nameOf});
    this.stack = [];
    // the spaces before the next token, before its ( and before its )
    this.before = '';
    this.open = '';
    this.close = '';
  }

  read() {
    const {tokens, stack} = this;
    while (tokens.left > 0) {
      this.token(tokens.u8());
      if (stack.length && stack[stack.length - 1].length > MAX_TEXT) unknown('a long formula');
    }
    if (stack.length !== 1 || !stack[0]) unknown('tokens');
    return stack[0];
  }

  // the spaces that were waiting
  take(place) {
    const spaces = this[place];
    this[place] = '';
    return spaces;
  }

  push(text) {
    this.stack.push(this.before ? this.take('before') + text : text);
  }

  pop() {
    const text = this.stack.pop();
    return text === undefined ? unknown('tokens') : text;
  }

  token(code) {
    const {tokens, context} = this;
    // the same token for a reference, a value or an array
    let id = code;
    if (id >= 0x60) id -= 0x40;
    else if (id >= 0x40) id -= 0x20;
    if (id >= 0x03 && id <= 0x11) {
      const second = this.pop();
      this.stack.push(`${this.pop()}${this.take('before')}${OPERATORS[id - 3]}${second}`);
      return;
    }
    switch (id) {
      case 0x12:
      case 0x13:
        this.push(`${id === 0x12 ? '+' : '-'}${this.pop()}`);
        break;
      case 0x14:
        this.stack.push(`${this.pop()}%`);
        break;
      case 0x15:
        this.push(`${this.take('open')}(${this.pop()}${this.take('close')})`);
        break;
      // an argument that is not there
      case 0x16:
        this.push('');
        break;
      case 0x17:
        this.push(quoted(tokens.chars(tokens.u16())));
        break;
      case 0x18:
        this.special(tokens.u8());
        break;
      case 0x19:
        this.attribute(tokens.u8());
        break;
      case 0x1c:
        this.push(errorOf(tokens.u8()));
        break;
      case 0x1d:
        this.push(tokens.u8() ? 'TRUE' : 'FALSE');
        break;
      case 0x1e:
        this.push(String(tokens.u16()));
        break;
      case 0x1f:
        this.push(numberOf(tokens.f64()));
        break;
      case 0x20:
        tokens.take(14);
        this.push(this.array());
        break;
      case 0x21: {
        const {name, count} = FUNCTIONS[tokens.u16()] || {};
        if (!name || count === undefined) unknown('a function');
        this.call(name, count);
        break;
      }
      case 0x22:
        this.callAny(tokens.u8(), tokens.u16());
        break;
      case 0x23:
        this.push((context.names[tokens.u32() - 1] || unknown('a name')).name);
        break;
      case 0x24:
      case 0x2c:
        this.push(this.cell(id === 0x2c));
        break;
      case 0x25:
      case 0x2d:
        this.push(this.area(id === 0x2d));
        break;
      // the bytes of these are the size of what comes next, which is there as usual
      case 0x26:
        tokens.take(6);
        this.extra.take(this.extra.u32() * 16);
        break;
      case 0x27:
      case 0x28:
        tokens.take(6);
        break;
      case 0x29:
        tokens.take(2);
        break;
      case 0x2a:
        tokens.take(6);
        this.push('#REF!');
        break;
      case 0x2b:
        tokens.take(12);
        this.push('#REF!');
        break;
      case 0x39: {
        const at = tokens.u16();
        this.push(context.nameIn(at, tokens.u32()));
        break;
      }
      case 0x3a:
      case 0x3b:
      case 0x3c:
      case 0x3d:
        this.inSheet(id);
        break;
      default:
        unknown(`the token ${code}`);
    }
  }

  // What is in another sheet. In a name its relative parts are offsets, and in a cell they are not
  inSheet(id) {
    const {tokens, context} = this;
    const prefix = context.prefix(tokens.u16());
    let text = '#REF!';
    if (id === 0x3a) text = this.cell(this.isName);
    else if (id === 0x3b) text = this.area(this.isName);
    else tokens.take(id === 0x3c ? 6 : 12);
    // the sheet is gone, and Excel does not open #REF!$A$1
    this.push(prefix === undefined ? '#REF!' : prefix + text);
  }

  place(row, col, isOffset) {
    const isRowRelative = (col & ROW_RELATIVE) !== 0;
    const isColRelative = (col & COL_RELATIVE) !== 0;
    let column = col & 0x3fff;
    if (isOffset) {
      // it goes around at the edge of the sheet
      if (isRowRelative) row = (((row + this.anchor[0]) % ROWS) + ROWS) % ROWS;
      if (isColRelative) column = (column + this.anchor[1]) % COLUMNS;
    }
    if (row >= ROWS) unknown('a row');
    return {
      row,
      column,
      rowText: `${isRowRelative ? '' : '$'}${row + 1}`,
      colText: (isColRelative ? '' : '$') + lettersOf(column),
    };
  }

  cell(isOffset) {
    const {tokens} = this;
    const row = tokens.u32();
    const {rowText, colText} = this.place(row, tokens.u16(), isOffset);
    return colText + rowText;
  }

  area(isOffset) {
    const {tokens} = this;
    const [row, lastRow, col, lastCol] = [tokens.u32(), tokens.u32(), tokens.u16(), tokens.u16()];
    const from = this.place(row, col, isOffset);
    const to = this.place(lastRow, lastCol, isOffset);
    if (from.row === 0 && to.row === ROWS - 1) return `${from.colText}:${to.colText}`;
    if (from.column === 0 && to.column === COLUMNS - 1) return `${from.rowText}:${to.rowText}`;
    return `${from.colText}${from.rowText}:${to.colText}${to.rowText}`;
  }

  // a part of a table, or a field of a pivot table
  special(kind) {
    const {tokens, context} = this;
    if (kind === 0x1d) {
      const at = tokens.u32();
      this.push((this.nameOf && this.nameOf(at)) || unknown('a field of a pivot table'));
      return;
    }
    if (kind !== 0x19) unknown('a token');
    const at = tokens.u16();
    const flags = tokens.u16();
    const id = tokens.u32();
    const [first, last] = [tokens.u16(), tokens.u16()];
    if (flags & 0x1000) {
      this.push('#REF!');
      return;
    }
    // of another file
    if (flags & 0x2000) {
      this.push(`${context.prefix(at) || unknown('a sheet')}${this.outerTable()}`);
      return;
    }
    const table = context.tables.get(id) || unknown('a table');
    const kindOfColumns = flags & 3;
    let columns = [];
    if (kindOfColumns === 1) columns = [table.columns[first]];
    else if (kindOfColumns === 2) columns = [table.columns[first], table.columns[last]];
    if (columns.includes(undefined)) unknown('a column of a table');
    this.push(tableText(table.name, (flags >> 2) & 31, columns));
  }

  outerTable() {
    const {extra} = this;
    const hasColumns = extra.u8();
    const rowType = extra.u16() & 31;
    const table = extra.chars(extra.u16());
    const columns = [];
    if (hasColumns) {
      extra.u16();
      const count = extra.u8() === 2 ? 2 : 1;
      for (let i = 0; i < count; i++) columns.push(extra.chars(extra.u16() & 0x7fff));
    }
    return tableText(table, rowType, columns);
  }

  // what helps to calculate or to show the formula
  attribute(kind) {
    const {tokens} = this;
    const value = tokens.u16();
    if (kind & 0x04) {
      tokens.take((value + 1) * 2);
    } else if (kind & 0x10) {
      this.push(`SUM(${this.pop()}${this.take('close')})`);
    } else if (kind & 0x40) {
      const type = value & 0xff;
      const spaces = (type & 1 ? '\n' : ' ').repeat(value >> 8);
      let place = 'before';
      if (type === 2 || type === 3) place = 'open';
      else if (type === 4 || type === 5) place = 'close';
      this[place] += spaces;
      if (this[place].length > MAX_TEXT) unknown('a long formula');
    }
  }

  call(name, count) {
    const {stack} = this;
    if (stack.length < count) unknown('arguments');
    const list = stack.splice(stack.length - count, count);
    this.push(`${name}(${list.join(',')}${this.take('close')})`);
  }

  callAny(parameters, number) {
    const count = parameters & 0x7f;
    if (number & 0x8000) {
      const name = COMMANDS.get(number & 0x7fff);
      // no other formula has a command
      if (!name || !this.context.isMacro) unknown('a command');
      // it asks the user first
      this.call(parameters & 0x80 ? `${name}?` : name, count);
    } else if (number === BY_NAME) {
      const {stack} = this;
      if (!count || stack.length < parameters) unknown('arguments');
      const [name] = stack.splice(stack.length - parameters, 1);
      // Excel does not open a file with this
      if (name.trimStart().startsWith('#')) unknown('a function without a name');
      this.call(name.trimStart(), parameters - 1);
    } else {
      const {name} = FUNCTIONS[number] || {};
      this.call(name || unknown('a function'), parameters);
    }
  }

  // an array constant: {1,2;3,4}
  array() {
    const {extra} = this;
    const rows = extra.u32();
    const cols = extra.u32();
    if (!rows || !cols || rows * cols > MAX_TEXT) unknown('an array');
    const lines = [];
    for (let row = 0; row < rows; row++) {
      const line = [];
      for (let col = 0; col < cols; col++) line.push(this.constant());
      lines.push(line.join(','));
    }
    return `{${lines.join(';')}}`;
  }

  constant() {
    const {extra} = this;
    switch (extra.u8()) {
      case 0:
        return numberOf(extra.f64());
      case 1:
        return quoted(extra.chars(extra.u16()));
      case 2:
        return extra.u8() ? 'TRUE' : 'FALSE';
      case 4: {
        const code = extra.u8();
        extra.take(3);
        return errorOf(code);
      }
      default:
        return unknown('an array');
    }
  }
}

module.exports = {
  Formulas,
  UnknownFormula,
  prefixOf,
  errorOf,
  lettersOf,
  cellOf,
  rangeOf,
};
