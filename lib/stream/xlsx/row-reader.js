/* eslint-disable max-classes-per-file */
// The rows that WorksheetReader gives, from the XML or from the packed rows of an engine.
const {SaxesParser} = require('saxes');
const Cell = require('../../doc/cell');
const Row = require('../../doc/row');
const colCache = require('../../utils/col-cache');
const utils = require('../../utils/utils');
const {STRINGS} = require('../../xlsx/damage');
const {EMPTY, NUMBER, SHARED, BOOLEAN, XML, STRING, RESULT, ERROR, FORMULA} = require('../../engine/types');

// Finds what is in a <c>: {ref, s, t, f, v}
class CellParser {
  constructor() {
    this.cell = null;
    this.current = null;
  }

  open({name, attributes}) {
    if (name === 'c') {
      this.cell = {
        ref: attributes.r,
        s: parseInt(attributes.s, 10),
        t: attributes.t,
      };
      this.isPhonetic = false;
    } else if (this.cell && (name === 'f' || name === 'v')) {
      this.current = this.cell[name] = {text: ''};
    } else if (this.cell && name === 'is') {
      this.cell.v = {text: ''};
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
  }

  close({name}) {
    if (name === 't') this.current = null;
  }

  // after </c>
  take() {
    const {cell} = this;
    this.cell = null;
    return cell;
  }
}

// the cells that an engine gives as text
const parseCells = texts => {
  const cells = [];
  if (!texts.length) return cells;
  const parser = new CellParser();
  const sax = new SaxesParser();
  sax.on('error', error => {
    throw error;
  });
  sax.on('opentag', node => parser.open(node));
  sax.on('text', value => parser.text(value));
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

const TYPES = {[SHARED]: 's', [BOOLEAN]: 'b', [RESULT]: 'str', [STRING]: 'inlineStr', [ERROR]: 'e'};

// a text without fonts, for the result of a formula
const plainOf = value => (value && value.richText ? value.richText.map(({text}) => text).join('') : value);

// the result of a formula. `type` is the one of the cell, and says what the text is
const resultOf = (type, text) => {
  switch (type) {
    case 'str':
      return utils.xmlDecode(text);
    case 'b':
      return parseInt(text, 10) !== 0;
    case 'e':
      return {error: text};
    default:
      return parseFloat(text);
  }
};

const decode = text => (text.includes('&') ? utils.xmlDecode(text) : text);

class RowReader {
  // `hyperlinks` is {address: hyperlink}, and gets more while the sheet comes, or null
  constructor(worksheet, {sharedStrings, styles, properties, options, _damage: damage}, hyperlinks) {
    this.worksheet = worksheet;
    this.onNoText = () => {
      const isWanted = !options || options.sharedStrings === 'cache';
      if (damage && isWanted) damage.add(STRINGS, sharedStrings ? 'has no text for some cells' : 'is missing');
    };
    this.sharedStrings = sharedStrings;
    this.styles = styles;
    this.date1904 = properties && properties.model && properties.model.date1904;
    this.hyperlinks = hyperlinks;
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
      if (style) row.style = style;
    }
    return row;
  }

  // `style` is only looked at here, because the loop over the cells is slower in Bun with it
  toDate(number, style) {
    return utils.toDate(number, this.date1904, style.numFmt);
  }

  // the value of a cell with t="d"
  dateOf(cell, text) {
    const value = utils.parseIsoDate(text);
    const isDate = typeof value === 'number' && utils.isDateFmt(cell.numFmt);
    return isDate ? utils.toDate(value, this.date1904, cell.numFmt) : value;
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
    if (c.s) {
      const style = styles.getStyleModel(c.s);
      if (style) cell.style = style;
    }

    if (c.f) {
      const value = {formula: c.f.text};
      if (c.v) value.result = this.resultOf(cell, c);
      cell.value = value;
    } else if (c.v) {
      const {text} = c.v;
      switch (c.t) {
        case 's':
          cell.value = this.sharedOf(text);
          break;
        case 'inlineStr':
        case 'str':
          cell.value = utils.xmlDecode(text);
          break;
        case 'e':
          cell.value = {error: text};
          break;
        case 'b':
          cell.value = parseInt(text, 10) !== 0;
          break;
        case 'd':
          cell.value = this.dateOf(cell, text);
          break;
        default:
          cell.value = utils.isDateFmt(cell.numFmt)
            ? utils.toDate(parseFloat(text), this.date1904, cell.numFmt)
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
      const style = this.styles.getStyleModel(id);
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
        value = decode(strings.get(values[i]));
      } else {
        return i;
      }

      const index = cols[i] - 1;
      const entry = styles[i] ? this.styleOf(styles[i]) : null;
      if (entry && entry.style) {
        slotStyles[index] = entry.style;
        if (entry.isDate && type === NUMBER) {
          // `value` can be a text too, and Bun is slower with it here
          const number = values[i];
          value = utils.excelToDate(number >= 60 || number < 1 || !entry.isDay ? number : number + 1, this.date1904);
        }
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
    const special = parseCells(sheet.xml);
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
        // eslint-disable-next-line no-bitwise
        const text = type & FORMULA ? formulas.get(formula++) : undefined;
        if (!isPlain || type === XML || type === ERROR || type === FORMULA + ERROR || text === '') {
          this.setCell(row, cellOf(row, type, text));
          continue;
        }

        const entry = styles[i] ? this.styleOf(styles[i]) : null;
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
            value = new Cell.PlainFormula(text, undefined);
            break;
          case FORMULA + RESULT:
            value = new Cell.PlainFormula(text, decode(strings.get(values[i])));
            break;
          case FORMULA + BOOLEAN:
            value = new Cell.PlainFormula(text, values[i] !== 0);
            break;
          case FORMULA + NUMBER:
            value = new Cell.PlainFormula(text, values[i]);
            break;
          default:
            value = decode(strings.get(values[i]));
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
