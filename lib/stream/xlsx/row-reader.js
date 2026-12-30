/* eslint-disable max-classes-per-file */
// The rows that WorksheetReader gives, from the XML or from the packed rows of an engine.
const {SaxParser} = require('../../utils/sax');
const Cell = require('../../doc/cell');
const Row = require('../../doc/row');
const colCache = require('../../utils/col-cache');
const utils = require('../../utils/utils');
const {TextParts} = require('./string-reader');
const {STRINGS} = require('../../xlsx/damage');
const {EMPTY, NUMBER, SHARED, BOOLEAN, XML, STRING, RESULT, ERROR, FORMULA} = require('../../engine/types');
const lazy = require('../../utils/lazy')({
  SharedFormula: () => require('../../utils/shared-formula'),
});

// Finds what is in a <c>: {ref, s, t, f, v}. `v` is {text}, and also has the `richText` of a text in the
// cell if the user wants the fonts
class CellParser {
  constructor({inlineRichText} = {}) {
    if (inlineRichText) this.parts = new TextParts();
    this.cell = null;
    this.current = null;
  }

  open({name, attributes}) {
    if (this.inText) this.parts.open({name, attributes});
    if (name === 'c') {
      this.cell = {
        ref: attributes.r,
        s: parseInt(attributes.s, 10),
        t: attributes.t,
      };
      this.isPhonetic = false;
    } else if (this.cell && name === 'f') {
      const {t, si = '', ref = ''} = attributes;
      this.current = this.cell.f = t === 'shared' ? {text: '', isShared: true, si, area: ref} : {text: ''};
    } else if (this.cell && name === 'v') {
      this.current = this.cell.v = {text: ''};
    } else if (this.cell && name === 'is') {
      this.cell.v = {text: ''};
      if (this.parts) {
        this.parts.reset();
        this.inText = true;
      }
    } else if (this.cell && name === 't' && !this.isPhonetic) {
      // one of the parts of a string
      this.current = this.cell.v = this.cell.v || {text: ''};
    } else if (name === 'rPh') {
      // how to say the text
      this.isPhonetic = true;
    }
  }

  text(value) {
    if (this.current) this.current.text += value;
    if (this.inText) this.parts.addText(value);
  }

  close({name}) {
    if (name === 'is' && this.inText) {
      this.inText = false;
      const {richText} = this.parts;
      if (richText.length && this.cell && this.cell.v) this.cell.v.richText = richText;
    }
    if (this.inText) this.parts.close({name});
    // the space before the next element is of nobody
    if (name === 't' || name === 'f' || name === 'v') this.current = null;
  }

  // after </c>
  take() {
    const {cell} = this;
    this.cell = null;
    return cell;
  }
}

// the cells that an engine gives as text
const parseCells = (texts, options) => {
  const cells = [];
  if (!texts.length) return cells;
  const parser = new CellParser(options);
  const sax = new SaxParser();
  sax.on('error', error => {
    throw error;
  });
  sax.on('opentag', node => parser.open(node));
  ['text', 'cdata'].forEach(name => sax.on(name, value => parser.text(value)));
  sax.on('closetag', ({name}) => {
    if (name === 'c') cells.push(parser.take());
    else parser.close({name});
  });
  sax.write('<all>');
  texts.forEach(text => sax.write(text));
  // an error if something is still open
  sax.write('</all>').close();
  return cells;
};

const attributeOf = (text, name) => {
  const match = new RegExp(`(?:^|\\s)${name}\\s*=\\s*["']([^"']*)`).exec(text);
  return match ? match[1] : undefined;
};

// Letters of the shared formulas of a sheet that may wait for the cells that use them, with some for each
// one that is not a letter. Excel itself has some thousands of them
const MOST = 2 ** 24;
const sizeOf = text => text.length + 100;
// and pieces of them, see `piecesOf`. A long formula may have one for every two letters
const MOST_PIECES = 2 ** 17;
// A longer one is not for Excel, which takes 8,192 letters
const LONGEST = 2 ** 15;
// A small file can have a long formula and millions of cells that use it. This is for all the texts of more
// than `SHORT` letters that are made for one file: 260,000 cells with 4,096 letters
const SHORT = 1000;
const MOST_MOVED = 2 ** 30;

// The formula of a cell that uses the one of another cell. Its text is made each time that somebody asks for
// it, because the rows of a block are there together, and all the texts of them would need much more memory
class CloneFormula extends Cell.PlainFormula {
  constructor(shared, row, col) {
    super(undefined, undefined);
    this.shared = shared;
    this.row = row;
    this.col = col;
  }

  get formula() {
    if (this.shared && !this.isCounted) {
      this.isCounted = true;
      if (!this.shared.owner.mayMove(this.shared)) this.formula = '';
    }
    const {shared} = this;
    if (!shared) return this.text;
    return lazy.SharedFormula.movePieces(shared.owner.piecesOf(shared), this.row - shared.row, this.col - shared.col);
  }

  set formula(value) {
    this.text = value;
    this.shared = undefined;
  }
}

// what a row keeps for a cell with a formula
const formulaOf = (clone, text, result) => {
  if (!clone) return new Cell.PlainFormula(text, result);
  clone.result = result;
  return clone;
};

const TYPES = {[SHARED]: 's', [BOOLEAN]: 'b', [RESULT]: 'str', [STRING]: 'inlineStr', [ERROR]: 'e'};

// a text without fonts, for the result of a formula
const plainOf = value => (value && value.richText ? value.richText.map(({text}) => text).join('') : value);

// the result of a formula. `type` is the one of the cell, and says what the text is
const resultOf = (type, text) => {
  switch (type) {
    case 'str':
    case 'inlineStr':
      return utils.decodeCodes(text);
    case 'b':
      return utils.parseCellBoolean(text);
    case 'e':
      return {error: text};
    default:
      return parseFloat(text);
  }
};

// The shared formulas of a sheet. A cell that uses one has its text only if the cell with the text came
// before, as in `workbook.xlsx.load`
class SharedFormulas {
  // `moved` is {count}, the letters of the long ones in all the sheets of the file until now
  constructor(moved, reader) {
    this.moved = moved;
    this.reader = reader;
    this.formulas = new Map();
    this.size = 0;
    this.nPieces = 0;
  }

  // `text` is the one of the cell itself. Gives the one that the cell has, '' if nobody knows it, or a
  // CloneFormula without its result
  find({si, area, text}, row, col) {
    if (area) this.add(si, area, text, row, col);
    if (text) return text;
    const shared = this.formulas.get(si);
    return shared && shared.text && shared.text.length <= LONGEST ? new CloneFormula(shared, row, col) : '';
  }

  add(si, area, text, row, col) {
    this.forget(si);
    const size = sizeOf(text);
    if (this.size + size > MOST) this.makeRoom(row);
    const last = /\d{1,7}$/.exec(area);
    // a text of an engine is a piece of a long one, and would keep all of it
    const own = Buffer.from(text).toString();
    this.formulas.set(si, {owner: this, si, text: own, row, col, lastRow: last ? +last[0] : row});
    this.size += size;
  }

  // The rows of a stream go, and what they leave here must not grow without an end
  makeRoom(row) {
    this.formulas.forEach(({lastRow}, si) => lastRow < row && this.forget(si));
    // with this, each of them is looked at only a few times
    if (this.size > MOST / 2) this.formulas.forEach((formula, si) => this.forget(si));
  }

  forget(si) {
    const formula = this.formulas.get(si);
    if (!formula) return;
    this.formulas.delete(si);
    this.size -= sizeOf(formula.text);
    if (formula.pieces) this.nPieces -= formula.pieces.length;
  }

  mayMove({text}) {
    if (text.length <= SHORT) return true;
    this.moved.count += text.length;
    if (this.moved.count <= MOST_MOVED) return true;
    this.reader.onNoFormula();
    return false;
  }

  // the text of a shared formula in pieces, for all the cells that use it
  piecesOf(shared) {
    if (shared.pieces) return shared.pieces;
    const pieces = lazy.SharedFormula.piecesOf(shared.text);
    if (this.nPieces + pieces.length <= MOST_PIECES && this.formulas.get(shared.si) === shared) {
      shared.pieces = pieces;
      this.nPieces += pieces.length;
    }
    return pieces;
  }
}

class RowReader {
  // `hyperlinks` is {address: hyperlink}, and gets more while the sheet comes, or null
  constructor(worksheet, workbook, hyperlinks) {
    const {sharedStrings, styles, properties, options, _damage: damage, _moved: moved = {count: 0}} = workbook;
    this.worksheet = worksheet;
    this.options = options || {};
    this.onNoText = () => {
      const isWanted = !options || options.sharedStrings === 'cache';
      if (damage && isWanted) damage.add(STRINGS, sharedStrings ? 'has no text for some cells' : 'is missing');
    };
    this.damage = damage;
    // to keep the parts of a millisecond of a date takes time, so somebody has to ask for them
    this.isExact = !!this.options.exactDates;
    this.sharedStrings = sharedStrings;
    this.styles = styles;
    // once for all the cells
    this.zeroStyle = styles && styles.zeroStyle;
    this.date1904 = properties && properties.model && properties.model.date1904;
    this.hyperlinks = hyperlinks;
    this.sharedFormulas = new SharedFormulas(moved, this);
    this.styleCache = [];
    this.lastRow = 0;
    this.lastCol = 0;
  }

  // a row without a number comes after the last one
  makeRow(number = this.lastRow + 1, height, styleId, hidden) {
    this.lastRow = number;
    this.lastCol = 0;
    const row = new Row(this.worksheet, number);
    if (utils.parseBoolean(hidden)) row.hidden = true;
    if (height) row.height = parseFloat(height);
    if (styleId) {
      const style = this.styles.getStyleModel(parseInt(styleId, 10));
      if (style) row._setFileStyle(style);
    }
    return row;
  }

  // `style` is only looked at if there is a reason, because the loop over the cells is slower in Bun with it
  toDate(number, style) {
    const isOld = number < 60 && number >= 1 && !this.date1904 && utils.isDayFmt(style.numFmt);
    const value = isOld ? number + 1 : number;
    return this.isExact ? utils.excelToDate(value, this.date1904) : utils.excelToPlainDate(value, this.date1904);
  }

  onNoFormula() {
    if (this.damage) this.damage.loseFormulas('formulas.stream', this.worksheet.name);
  }

  // the value of a cell with t="d"
  dateOf(cell, text) {
    const value = utils.parseIsoDate(text);
    const isDate = typeof value === 'number' && utils.isDateFmt(cell.numFmt);
    return isDate ? this.toDate(value, cell) : value;
  }

  // the shared string with this number, or the number if the user has them
  sharedOf(text) {
    const {sharedStrings} = this;
    const index = parseInt(text, 10);
    if (!sharedStrings || sharedStrings[index] === undefined) this.onNoText();
    return sharedStrings ? sharedStrings[index] : {sharedString: index};
  }

  // the result of the formula of a cell. Excel does not write a shared string there, other programs do
  resultOf(cell, {t, v: {text}}) {
    if (t === 'd') return this.dateOf(cell, text);
    return t === 's' ? plainOf(this.sharedOf(text)) : resultOf(t, text);
  }

  // puts a cell of CellParser in the row
  setCell(row, c) {
    const {styles, hyperlinks} = this;
    // and a cell without an address too
    const col = c.ref ? colCache.decodeAddress(c.ref).col : this.lastCol + 1;
    this.lastCol = col;
    const cell = row.getCell(col);
    const style = c.s ? styles.getStyleModel(c.s) : c.v && this.zeroStyle;
    if (style) cell.style = style;

    if (c.f) {
      c.f.text = utils.decodeCodes(c.f.text);
      const found = c.f.isShared ? this.sharedFormulas.find(c.f, row.number, col) : c.f.text;
      const value = {formula: typeof found === 'string' ? found : found.formula};
      if (!found) this.onNoFormula();
      if (c.v) value.result = this.resultOf(cell, c);
      cell.value = value;
    } else if (c.v) {
      const {text} = c.v;
      switch (c.t) {
        case 's':
          cell.value = this.sharedOf(text);
          break;
        case 'inlineStr':
          cell.value = c.v.richText ? {richText: c.v.richText} : utils.decodeCodes(text);
          break;
        case 'str':
          cell.value = utils.decodeCodes(text);
          break;
        case 'e':
          cell.value = {error: text};
          break;
        case 'b':
          cell.value = utils.parseCellBoolean(text);
          break;
        case 'd':
          cell.value = this.dateOf(cell, text);
          break;
        default:
          cell.value = utils.isDateFmt(cell.numFmt)
            ? this.toDate(parseFloat(text), cell)
            : parseFloat(text);
      }
    }

    const hyperlink = hyperlinks && hyperlinks[c.ref || cell.address];
    if (hyperlink) {
      cell.text = cell.value;
      cell.value = undefined;
      cell.hyperlink = hyperlink;
    }
  }

  styleOf(id) {
    let entry = this.styleCache[id];
    if (!entry) {
      const style = id ? this.styles.getStyleModel(id) : this.zeroStyle;
      const isDate = !!style && utils.isDateFmt(style.numFmt);
      // if the first days of 1900 are special in it, see `toDate` in utils.js
      const isDay = isDate && !this.date1904 && utils.isDayFmt(style.numFmt);
      entry = this.styleCache[id] = {style, isDate, isDay};
    }
    return entry;
  }

  // Puts the texts, numbers and dates of cells from `i` on in a row that has room for them. Gives the place of the
  // first cell that is something else, or `end`. Most cells are like these, and a small function is faster
  // `isBare` says that the columns have no style
  _fillRow(row, sheet, i, end, isBare) {
    const {cols, types, values, styles, strings} = sheet;
    const {sharedStrings} = this;
    const {_slots: slots, _styles: slotStyles} = row;
    const isEmpty = isBare && Cell.isEmptyStyle(row.style);
    for (; i < end; i++) {
      const type = types[i];
      let value;
      if (type === NUMBER) {
        value = values[i];
      } else if (type === SHARED) {
        value = sharedStrings ? sharedStrings[values[i]] : undefined;
        if (typeof value !== 'string') return i;
      } else if (type === RESULT) {
        value = strings.get(values[i]);
      } else {
        return i;
      }

      const index = cols[i] - 1;
      const entry = styles[i] || this.zeroStyle ? this.styleOf(styles[i]) : null;
      if (entry && entry.style) {
        if (entry.isDate && type === NUMBER) value = this.toDate(value, entry.style);
        slotStyles[index] = entry.style;
      } else if (isEmpty) {
        slotStyles[index] = Cell.EMPTY_STYLE;
      } else {
        const style = row._styleFor(index + 1);
        slotStyles[index] = style;
        if (type === NUMBER && utils.isDateFmt(style.numFmt)) value = this.toDate(value, style);
      }
      slots[index] = value;
    }
    return end;
  }

  // All the rows of a block, see engine/types.js. The same as with the functions above, but plain
  // values go to the row without a Cell
  makeRows(sheet) {
    const {worksheet, sharedStrings} = this;
    const {rows, ends, attributes, cols, types, values, styles, strings, formulas} = sheet;
    const special = parseCells(sheet.xml, this.options);
    const isSlow = !!this.hyperlinks && Object.keys(this.hyperlinks).length > 0;
    const list = new Array(rows.length);
    // if the first columns, up to `known`, have no style. The user gets the rows after all of them are ready
    let isBare = true;
    let known = 0;
    let i = 0;
    let attribute = 0;
    let formula = 0;

    // what CellParser gives for this one
    const cellOf = (row, type, text) => {
      if (type === XML) {
        const found = special[values[i]];
        if (!found.ref) found.ref = colCache.n2l(cols[i]) + row.number;
        return found;
      }
      const kind = type & ~FORMULA; // eslint-disable-line no-bitwise
      const cell = {ref: colCache.n2l(cols[i]) + row.number, s: styles[i], t: TYPES[kind]};
      if (text !== undefined) cell.f = {text};
      if (kind === NUMBER || kind === SHARED || kind === BOOLEAN) cell.v = {text: String(values[i])};
      else if (kind !== EMPTY) cell.v = {text: strings.get(values[i])};
      return cell;
    };

    for (let k = 0; k < rows.length; k++) {
      const end = ends[k];
      let row;
      if (attribute < attributes.length && attributes[attribute].row === k) {
        const {text} = attributes[attribute++];
        row = this.makeRow(rows[k], attributeOf(text, 'ht'), attributeOf(text, 's'), attributeOf(text, 'hidden'));
      } else {
        row = new Row(worksheet, rows[k]);
      }

      let isPlain = !isSlow && end > i;
      for (let at = i + 1; at < end; at++) isPlain = isPlain && cols[at] > cols[at - 1];
      if (isPlain) {
        // the columns only go up
        row._reserve(cols[end - 1], cols[end - 1] === end - i);
        worksheet.getColumn(cols[end - 1]);
        while (isBare && known < cols[end - 1]) isBare = Cell.isEmptyStyle(worksheet.getColumn(++known).style);
      }

      for (; i < end; i++) {
        if (isPlain) {
          i = this._fillRow(row, sheet, i, end, isBare);
          if (i === end) break;
        }
        const type = types[i];
        let text;
        let clone;
        // eslint-disable-next-line no-bitwise
        if (type & FORMULA) {
          text = formulas.get(formula++);
          // one that is shared, see engine/types.js
          if (text.charCodeAt(0) === 0) {
            const [, si, area, own] = text.split('\0');
            const found = this.sharedFormulas.find({si, area, text: own}, row.number, cols[i]);
            if (typeof found === 'string') text = found;
            else clone = found;
          }
        }
        if (!isPlain || type === XML || type === ERROR || type === FORMULA + ERROR || text === '') {
          this.setCell(row, cellOf(row, type, clone ? clone.formula : text));
          continue;
        }

        const entry = styles[i] || this.zeroStyle ? this.styleOf(styles[i]) : null;
        let style;
        let isDate;
        if (entry && entry.style) {
          ({style, isDate} = entry);
        } else {
          style = row._styleFor(cols[i]);
          isDate = style !== Cell.EMPTY_STYLE && utils.isDateFmt(style.numFmt);
        }

        let value;
        switch (type) {
          case EMPTY:
            value = null;
            break;
          case NUMBER:
            value = isDate ? this.toDate(values[i], style) : values[i];
            break;
          case SHARED:
            value = sharedStrings ? sharedStrings[values[i]] : {};
            if (value === undefined) {
              this.onNoText();
              value = null;
            } else if (typeof value === 'object' && value !== null) {
              this.setCell(row, cellOf(row, type));
              continue;
            }
            break;
          case BOOLEAN:
            value = values[i] !== 0;
            break;
          case FORMULA + EMPTY:
            value = formulaOf(clone, text, undefined);
            break;
          case FORMULA + RESULT:
            value = formulaOf(clone, text, strings.get(values[i]));
            break;
          case FORMULA + BOOLEAN:
            value = formulaOf(clone, text, values[i] !== 0);
            break;
          case FORMULA + NUMBER:
            value = formulaOf(clone, text, values[i]);
            break;
          default:
            value = strings.get(values[i]);
        }
        row._setPlain(cols[i], value, style);
      }
      list[k] = row;
    }
    if (rows.length) this.lastRow = rows[rows.length - 1];
    return list;
  }
}

module.exports = {CellParser, RowReader};
