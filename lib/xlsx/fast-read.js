// From the packed columns that an engine reads to the rows of a worksheet.
// Rows are made when somebody needs them. Plain values go to the row as they are. Every other
// cell goes through the CellXform of ExcelJS.
const Enums = require('../doc/enums');
const Cell = require('../doc/cell');
const Row = require('../doc/row');
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const FastSax = require('../utils/fast-sax');
const {
  EMPTY,
  NUMBER,
  SHARED,
  BOOLEAN,
  XML,
  STRING,
  RESULT,
  ERROR,
  FORMULA,
  Refusal,
} = require('../engine/types');
const WorksheetXform = require('./xform/sheet/worksheet-xform');
const {linkOf} = require('./hyperlinks');
const SharedStringXform = require('./xform/strings/shared-string-xform');
const SharedStringsXform = require('./xform/strings/shared-strings-xform');
const {hasCodes, plainNames} = require('./keep/xml');

const lazy = require('../utils/lazy')({
  Sax: () => require('../utils/sax'),
  CellXform: () => require('./xform/sheet/cell-xform'),
});

const {ValueType} = Enums;
const MS_PER_DAY = 24 * 3600 * 1000;

// The models of the children of a root, one after the other, or undefined if they are not all whole
const readElements = ({events, nodes}, count, xform) => {
  const models = [];
  let depth = 0;
  let done = true;
  for (const event of events) {
    if (typeof event === 'object') {
      if (depth++ === 0) continue;
      if (depth === 2) done = false;
      else if (done) return undefined;
      xform.parseOpen(event);
    } else if (typeof event === 'string') {
      if (depth > 1) xform.parseText(event);
      else if (depth === 1) return undefined;
    } else if (--depth > 0) {
      done = !xform.parseClose(nodes[event].name);
      if (done !== (depth === 1)) return undefined;
      if (done) models.push(xform.model);
    }
  }
  return models.length === count ? models : undefined;
};

// The model of a whole file, or undefined if XmlReader must say what is wrong
const readWhole = ({events, nodes}, xform) => {
  const last = events.length - 1;
  try {
    for (let i = 0; i <= last; i++) {
      const event = events[i];
      if (typeof event === 'string') xform.parseText(event);
      else if (typeof event === 'object') xform.parseOpen(event);
      else if (!xform.parseClose(nodes[event].name)) return i === last ? xform.model : undefined;
    }
  } catch (error) {
    // the same again, with the position
  }
  return undefined;
};

// BaseXform.parseStream for texts that are all here, without waiting. Each text is one element
class XmlReader {
  constructor() {
    this.depth = 0;
    this.done = false;
    this._parser = undefined;
  }

  // almost no sheet needs it, and to make one takes as long as to read a small sheet
  get parser() {
    if (this._parser) return this._parser;
    const parser = new lazy.Sax.SaxParser();
    parser.on('error', error => {
      throw error;
    });
    parser.on('opentag', node => {
      this.depth++;
      if (this.xform) this.xform.parseOpen(node);
    });
    const addText = value => {
      if (this.xform && !this.done) this.xform.parseText(value);
    };
    parser.on('text', addText);
    parser.on('cdata', addText);
    parser.on('closetag', node => {
      this.depth--;
      // at an element that it does not know, ExcelJS leaves the rest of the file
      if (this.done) throw new Error('the element ends too early');
      this.done = !this.xform.parseClose(node.name);
    });
    this._parser = parser;
    return parser;
  }

  // many small elements, all with the same parser and the same xform: to make one takes longer than to use it
  readAll(texts, makeXform) {
    if (!texts.length) return [];
    const found = FastSax.read(`<all>${texts.join('')}</all>`);
    const models = found && readElements(found, texts.length, makeXform());
    if (models) return models;
    try {
      const xform = makeXform();
      this.parser.write('<all>');
      return texts.map(text => {
        this.xform = xform;
        this.done = false;
        this.parser.write(text);
        if (!this.done || this.depth !== 1) throw new Error('the element does not end');
        return this.xform.model;
      });
    } catch (error) {
      // the error of the original code has the right position
      throw new Refusal(error.message);
    }
  }

  // a file
  read(text, makeXform) {
    const found = FastSax.read(text);
    const model = found && readWhole(found, makeXform());
    if (model) return model;
    const xform = makeXform();
    try {
      this.xform = xform;
      this.parser.write(text).close();
    } catch (error) {
      throw new Refusal(error.message);
    }
    return xform.model;
  }
}

// A text that has only characters that mean themselves, but for codes like _x000D_
// eslint-disable-next-line no-control-regex
const PLAIN_TEXT = /^<si><t(?: xml:space="preserve")?>([^<>&\0-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]*)<\/t><\/si>$/;

// Same job as SharedStringsXform when reading
class ReadStrings {
  constructor({head, tail, strings, xml}) {
    // only to know that nothing is wrong there
    new XmlReader().read(plainNames(head + tail), () => new SharedStringsXform());
    this.strings = strings;
    this.special = new Map();
    this.cache = new Array(strings.length).fill(undefined);
    let isCoded = false;
    const others = xml.filter(({index, text}) => {
      const [, plain] = PLAIN_TEXT.exec(text) || [];
      if (plain === undefined) return true;
      const value = utils.decodeCodes(plain);
      // a file may have many thousands, and a Map would take longer
      this.cache[index] = value;
      if (value !== plain) isCoded = isCoded || hasCodes(plain);
      return false;
    });
    const texts = others.map(({text}) => text);
    // see keep/cells.js
    this.hasPhonetics = texts.some(text => text.includes('<rPh'));
    this.hasCodes = isCoded || texts.some(hasCodes);
    new XmlReader()
      .readAll(texts, () => new SharedStringXform())
      .forEach((model, i) => this.special.set(others[i].index, model));
  }

  get length() {
    return this.strings.length;
  }

  // many cells can have the same string, so it is made once
  getString(index) {
    let value = this.cache[index];
    if (value === undefined) {
      value = this.special.get(index);
      if (value === undefined) value = this.strings.get(index);
      this.cache[index] = value;
    }
    return value;
  }
}

// How to find an attribute in the tag of a row: ` ht="`, as almost all programs write it, or with a RegExp
const ROW = Object.fromEntries(
  ['s', 'ht', 'customHeight', 'hidden', 'outlineLevel', 'collapsed'].map(name => [
    name,
    {usual: ` ${name}="`, any: new RegExp(`(?:^|\\s)${name}\\s*=\\s*["']([^"']*)`)},
  ])
);
// almost always, if the height is fixed
const FIXED = ' customHeight="1"';
const UNUSUAL_TAG = /^[^ ]|'|=[^"]| =|[\t\n\r]/;

const attributeOf = (tag, {usual, any}, isUsual) => {
  if (!isUsual) return (any.exec(tag) || [])[1];
  const at = tag.indexOf(usual);
  return at < 0 ? undefined : tag.slice(at + usual.length, tag.indexOf('"', at + usual.length));
};

// The attributes of a row after ` r="12"`, that almost all programs write first
const withoutNumber = tag => {
  if (!tag.startsWith(' r="')) return tag;
  const end = tag.indexOf('"', 4) + 1;
  return end === tag.length || tag.charCodeAt(end) === 32 ? tag.slice(end) : tag;
};

// how many numbers a formula has in `shares.data`
const SHARE = 4;

// These two are classes for the garbage collector. When many objects of an object literal live long, V8 makes the next
// ones in the old part of the heap. There they stay after their end, until the slow collection, and one that points to
// the rows of a sheet keeps the whole sheet. V8 does not do this with what a class makes
class RowStyles {
  constructor(rows) {
    this.rows = rows;
  }

  getStyleModel(id) {
    return this.rows.styleOf(id).snapshot;
  }
}

// what WorksheetXform.reconcile gives to the xforms of the rows
class RowOptions {
  constructor(rows, options) {
    this.styles = new RowStyles(rows);
    this.sharedStrings = options.sharedStrings;
    this.date1904 = options.date1904;
    this.hyperlinkMap = options.hyperlinkMap;
    this.tooltips = options.tooltips;
    this.linkRanges = options.linkRanges;
    this.commentsMap = options.commentsMap;
    this.dynamicArrays = options.dynamicArrays;
    this.formulae = {};
    // `styleOf` puts it here
    this.zeroStyle = undefined;
  }
}

// Most sheets have the rows 1, 2, 3 and so on. Then the number of a row says where it is
const isEachRow = rows => {
  for (let k = 0; k < rows.length; k++) if (rows[k] !== k + 1) return false;
  return true;
};

// A cell has the formula of another one, and nobody knows its text
const loseFormula = ({damage, sheetName}) => {
  if (damage) damage.loseFormulas('formulas.shared', sheetName);
};

// Most sheets have nothing for these lists, and a file may have many sheets
const EMPTY_MAP = new Map();
const EMPTY_SET = new Set();

// how many rows go together where V8 has to see many calls. See `_lookAtRows`
const SOME = 64;

const checkString = (index, count) => {
  if (!(index >= 0 && index < count)) throw new Refusal('no such shared string');
};

// The number at the end of an address, or -1. A sheet can have an address for each of thousands of links
const rowOf = address => {
  let at = address.length;
  let row = 0;
  for (let place = 1; at > 0; place *= 10) {
    const digit = address.charCodeAt(at - 1) - 48;
    if (!(digit >= 0 && digit <= 9)) break;
    row += digit * place;
    at--;
  }
  return at === address.length ? -1 : row;
};

// The rows of a sheet that nobody asked for yet
class LazyRows {
  // `options` is what WorksheetXform.reconcile gives to the xforms of the rows
  constructor(sheet, options) {
    this.sheet = sheet;
    this._cellXform = undefined;
    // the result of a formula that is a text without characters. In an .xls it is this text
    this.emptyText = Cell.keepsEmptyResults ? '' : Cell.EMPTY_TEXT;
    this.options = new RowOptions(this, options);
    this.epoch = utils.epochOf(options.date1904);
    this.styles = options.styles;
    this.styleCache = [];
    this.rowStyles = EMPTY_MAP;

    const {rows, shares, attributes, xml} = sheet;
    this.xml = new XmlReader().readAll(xml, () => new lazy.CellXform());
    // where each formula has its numbers in `shares.data`. Most sheets have none
    this.shares = shares;
    this.shareOf = undefined;
    if (shares.data.length) {
      this.shareOf = new Int32Array(sheet.formulas.length).fill(-1);
      for (let at = 0; at < shares.data.length; at += SHARE) this.shareOf[shares.data[at]] = at;
    }
    this.attributes = attributes.length ? new Map() : EMPTY_MAP;
    // rows with a height that is not fixed
    this.autoRows = EMPTY_SET;
    for (let k = 0, known = new Map(); k < attributes.length; k += SOME) this._readTags(attributes, k, known);

    // rows with a link or a comment: each of their cells needs a look at the maps
    this.special = EMPTY_SET;
    [options.hyperlinkMap, options.commentsMap].forEach(map =>
      Object.keys(map || {}).forEach(address => {
        const row = rowOf(address);
        if (row < 0) return;
        if (this.special === EMPTY_SET) this.special = new Set();
        this.special.add(row);
      })
    );

    // number => position. The last one wins, as in ExcelJS
    this.index = isEachRow(rows) ? undefined : new Map();
    this.lastRow = 0;
    for (let k = 0; k < rows.length; k++) {
      if (this.index) this.index.set(rows[k], k);
      if (rows[k] > this.lastRow) this.lastRow = rows[k];
    }
    // the styles of the row that was made last
    this.lastStyles = [];

    this.lastCol = 0;
    const nStrings = options.sharedStrings ? options.sharedStrings.length : 0;
    this.xml.forEach(({type, value, ssId}) => {
      if (type === ValueType.String && typeof value === 'number') checkString(value, nStrings);
      if (ssId !== undefined) checkString(ssId, nStrings);
    });
    // how many formulas come before each row, if there are some
    this.firstFormula = undefined;
    // The master of each clone of a shared formula. ExcelJS finds it only if it comes first, and
    // it may be in a row that is not made yet, so find them all now
    this.masters = EMPTY_MAP; // position of the clone => address, for those in `xml`
    this.masterOf = this.shareOf && new Array(shares.data.length / SHARE).fill(undefined);
    let nFormulas = 0;
    for (let k = 0; k < rows.length; k += SOME) {
      nFormulas = this._lookAtRows(k, Math.min(k + SOME, rows.length), nFormulas, nStrings);
    }
    if (this.shareOf || this.xml.length) this._findMasters(options);
  }

  // The attributes of some rows, from `from` on. Many rows have the same ones but for their number, and get the same
  // object. When each row has others, to look for them in `known` would only take time
  _readTags(list, from, known) {
    const end = Math.min(from + SOME, list.length);
    const canKnow = known.size * 4 <= from;
    for (let i = from; i < end; i++) {
      const {row, text} = list[i];
      const tag = withoutNumber(text);
      let found = canKnow ? known.get(tag) : undefined;
      if (!found) {
        found = this._readTag(tag);
        if (canKnow) known.set(tag, found);
      }
      this.attributes.set(row, found);
      if (found.isAuto) this._addAuto(row);
    }
  }

  _readTag(tag) {
    const isUsual = !UNUSUAL_TAG.test(tag);
    const {style} = this.styleOf(parseInt(attributeOf(tag, ROW.s, isUsual), 10) || 0);
    const height = parseFloat(attributeOf(tag, ROW.ht, isUsual));
    return {
      height,
      hidden: utils.parseBoolean(attributeOf(tag, ROW.hidden, isUsual)),
      outlineLevel: parseInt(attributeOf(tag, ROW.outlineLevel, isUsual), 10) || 0,
      collapsed: utils.parseBoolean(attributeOf(tag, ROW.collapsed, isUsual)),
      style: style && this.rowStyleOf(style),
      named: style && style[Cell.NAMED],
      isAuto: !!height && !tag.includes(FIXED) && !utils.parseBoolean(attributeOf(tag, ROW.customHeight, isUsual)),
    };
  }

  // Looks at the cells of the rows from the position `k` to `end`, that have `nFormulas` before them. Gives how many
  // there are after them. Some rows at a time: V8 throws away the fast code of a loop that is in use only once for
  // each file, and that of a method that many calls use stays
  _lookAtRows(k, end, nFormulas, nStrings) {
    const {rows, ends, cols, types, values, styles} = this.sheet;
    let lastStyle = 0;
    let i = k ? ends[k - 1] : 0;
    for (; k < end; k++) {
      if (nFormulas) this.firstFormula[k] = nFormulas;
      for (const last = ends[k]; i < last; i++) {
        const type = types[i];
        if (type & FORMULA) {
          if (!nFormulas) this.firstFormula = new Uint32Array(rows.length);
          nFormulas++;
        }
        // The user may change a style after the first rows are made, so look at all of them now. Cells next to each
        // other often have the same one
        if (styles[i] !== lastStyle) {
          lastStyle = styles[i];
          if (lastStyle) this.styleOf(lastStyle);
        }
        if (type === SHARED) checkString(values[i], nStrings);
        if (cols[i] > this.lastCol) this._widen(i, rows[k]);
      }
    }
    return nFormulas;
  }

  // Which cell has the text of each shared formula. Not in the loop above: most sheets have none, and what a loop does
  // only now and then makes V8 throw its fast code away
  _findMasters(options) {
    const {sheet, shares, shareOf, masterOf} = this;
    const {rows, ends, cols, types, count, formulas} = sheet;
    const {data, names} = shares;
    const isShared = names.map(name => name === 'shared');
    // a Map, because the names are numbers, and an object with these grows as a list does
    const masters = new Map();
    let k = 0;
    let nFormulas = 0;
    for (let i = 0; i < count; i++) {
      const type = types[i];
      while (i >= ends[k]) k++;
      if (type === XML) this._noteXml(i, rows[k], masters, options);
      if (!(type & FORMULA)) continue; // eslint-disable-line no-continue
      const at = type !== XML && shareOf ? shareOf[nFormulas] : -1;
      if (at >= 0 && isShared[data[at + 1] - 1]) {
        const si = names[data[at + 2] - 1];
        const ref = data[at + 3];
        if (ref && names[ref - 1]) {
          masters.set(si, colCache.n2l(cols[i]) + rows[k]);
        } else {
          const master = masters.get(si);
          masterOf[at / SHARE] = master;
          if (!master && !formulas.get(nFormulas)) loseFormula(options);
        }
      }
      nFormulas++;
    }
  }

  // A cell that only CellXform can read. This and `_widen` are rare in most files, and the loop is shorter without them
  _noteXml(i, number, masters, options) {
    const cell = this.xml[this.sheet.values[i]];
    const address = colCache.n2l(this.sheet.cols[i]) + number;
    if (!cell.address) cell.address = address;
    if (cell.shareType !== 'shared') return;
    if (cell.ref) {
      masters.set(cell.si, address);
      return;
    }
    if (this.masters === EMPTY_MAP) this.masters = new Map();
    const master = masters.get(cell.si);
    this.masters.set(i, master);
    // the text may be in the cell too
    if (!master && !cell.formula) loseFormula(options);
  }

  // a cell to the right of all before it
  _widen(i, number) {
    const {cols, types, values, styles} = this.sheet;
    const type = types[i];
    const isEmpty = type === XML ? this.xml[values[i]].type === ValueType.Merge : type === EMPTY && !styles[i];
    if (
      isEmpty &&
      !(this.isSpecial(number) && linkOf(this.options, colCache.n2l(cols[i]) + number, ValueType.Null))
    ) {
      return;
    }
    this.lastCol = cols[i];
  }

  _addAuto(row) {
    if (this.autoRows === EMPTY_SET) this.autoRows = new Set();
    this.autoRows.add(row);
  }

  styleOf(id) {
    let entry = this.styleCache[id];
    if (!entry) {
      const {styles} = this;
      const style = (styles && (id ? styles.getStyleModel(id) : styles.zeroStyle)) || undefined;
      const isDate = !!style && utils.isDateFmt(style.numFmt);
      entry = {
        style,
        isDate,
        // if the first days of 1900 are special in it, see `toDate` in utils.js
        isDay: isDate && !this.options.date1904 && utils.isDayFmt(style.numFmt),
        // for CellXform.reconcile, that only looks at the format
        snapshot: style && {numFmt: style.numFmt},
      };
      this.styleCache[id] = entry;
      if (!id) this.options.zeroStyle = entry.snapshot;
    }
    return entry;
  }

  // a row gets a copy of its style
  rowStyleOf(style) {
    let json = this.rowStyles.get(style);
    if (!json) {
      json = JSON.stringify(style);
      if (this.rowStyles === EMPTY_MAP) this.rowStyles = new Map();
      this.rowStyles.set(style, json);
    }
    return json;
  }

  // the finished model of a cell
  reconciled(i, address, formula) {
    const model = this.modelOf(i, address, formula);
    const {style} = this.styleOf(model.styleId || 0);
    if (this.sheet.types[i] === XML) this.options.formulae = {[model.si]: this.masters.get(i)};
    if (!this._cellXform) this._cellXform = new lazy.CellXform();
    this._cellXform.reconcile(model, this.options);
    if (style) model.style = style;
    return model;
  }

  // the model that CellXform.parse gives for a cell
  modelOf(i, address, formula) {
    const {types, values, styles, strings} = this.sheet;
    const type = types[i];
    if (type === XML) return this.xml[values[i]];

    const model = {address, styleId: styles[i] || undefined};
    let value;
    switch (type & ~FORMULA) {
      case NUMBER:
        model.type = ValueType.Number;
        value = values[i];
        break;
      case SHARED:
        model.type = ValueType.String;
        value = values[i];
        break;
      case BOOLEAN:
        model.type = ValueType.Boolean;
        value = values[i] !== 0;
        break;
      case STRING:
        model.type = ValueType.String;
        value = strings.get(values[i]);
        break;
      case RESULT:
        model.type = ValueType.String;
        value = strings.get(values[i]);
        break;
      case ERROR:
        model.type = ValueType.Error;
        value = {error: strings.get(values[i])};
        break;
      default:
        model.type = model.styleId ? ValueType.Null : ValueType.Merge;
    }
    if (type & FORMULA) {
      this._addFormula(model, formula, value);
    } else if (value !== undefined) {
      model.value = value;
    }
    return model;
  }

  // As CellXform.reconcile leaves it for a shared formula. It takes the fields away that only the file needs, and an object
  // that loses one takes much more memory
  _addFormula(model, formula, value) {
    const {data, names} = this.shares;
    const at = this.isShare(formula) ? this.shareOf[formula] : -1;
    const shareType = at < 0 ? undefined : names[data[at + 1] - 1];
    const ref = at < 0 ? undefined : names[data[at + 3] - 1];
    const isShared = shareType === 'shared';
    model.type = ValueType.Formula;
    if (!isShared) model.si = at < 0 ? undefined : names[data[at + 2] - 1];
    if (!isShared || ref) model.shareType = shareType;
    model.ref = ref;
    model.formula = this.sheet.formulas.get(formula) || undefined;
    if (value === '' && this.emptyText) model[this.emptyText] = true;
    else if (value !== undefined) model.result = value;
    if (isShared && !ref) model.sharedFormula = this.masterOf[at / SHARE];
  }

  // if the tag of a formula has more than the formula
  isShare(formula) {
    return this.shareOf !== undefined && this.shareOf[formula] >= 0;
  }

  isSpecial(number) {
    const {linkRanges} = this.options;
    return this.special.has(number) || (!!linkRanges && linkRanges.hasRow(number));
  }

  has(number) {
    return this.placeOf(number) !== undefined;
  }

  // Puts the rows that are not made yet in the list `made`, in the order of the file
  makeAll(worksheet, made) {
    const numbers = this.index && [...this.index.keys()];
    const count = numbers ? numbers.length : this.lastRow;
    for (let i = 0; i < count; i += SOME) this._makeSome(worksheet, made, numbers, i, Math.min(i + SOME, count));
  }

  _makeSome(worksheet, made, numbers, from, end) {
    for (let i = from; i < end; i++) {
      const number = numbers ? numbers[i] : i + 1;
      if (!made[number - 1]) made[number - 1] = this.makeRow(worksheet, number);
    }
  }

  // which row of the file has this number, from 0 on
  placeOf(number) {
    if (this.index) return this.index.get(number);
    return this.sheet.rows[number - 1] === number ? number - 1 : undefined;
  }

  // the date for a number in a cell with this style
  toDate(number, id) {
    // Almost all dates, without a call. See excelToDate in utils.js
    if (number >= 1e4 && number < 1e7) {
      const time = (number - this.epoch) * MS_PER_DAY;
      const ms = Math.round(time);
      if (Math.abs(time - ms) < 1e-3) return new Date(ms);
    }
    const isOld = number < 60 && number >= 1 && this.styleOf(id).isDay;
    return utils.excelToDate(isOld ? number + 1 : number, this.options.date1904);
  }

  // the value of a formula, or undefined if the cell needs a model
  valueOfOther(i, type, formula) {
    if (!(type & FORMULA) || type === FORMULA + ERROR || this.isShare(formula)) return undefined;
    const {values, styles, strings, formulas} = this.sheet;
    const {isDate} = this.styleOf(styles[i]);
    const kind = type - FORMULA;
    let result;
    if (kind === NUMBER) {
      result = isDate ? this.toDate(values[i], styles[i]) : values[i];
    } else if (kind === RESULT) {
      result = strings.get(values[i]) || this.emptyText;
      // ExcelJS makes a date of any result
      if (isDate && result !== Cell.EMPTY_TEXT) return undefined;
    } else if (kind === BOOLEAN) {
      if (isDate) return undefined;
      result = values[i] !== 0;
    } else if (isDate && kind !== EMPTY) {
      return undefined;
    }
    return new Cell.PlainFormula(formulas.get(formula), result);
  }

  putModel(row, i, number, formula) {
    const col = this.sheet.cols[i];
    const address = colCache.n2l(col) + number;
    const model = this.reconciled(i, address, formula);
    if (model.type !== ValueType.Merge) row.getCellEx({address, row: number, col}).model = model;
  }

  // Row.model = the model that RowXform gives, without the model
  makeRow(worksheet, number) {
    const k = this.placeOf(number);
    const {ends, cols, types, values, styles} = this.sheet;
    const {sharedStrings} = this.options;
    const row = new Row(worksheet, number);
    const special = this.isSpecial(number);
    const {styleCache} = this;
    let formula = this.firstFormula ? this.firstFormula[k] : 0;

    const end = ends[k];
    const first = k ? ends[k - 1] : 0;
    // almost always the last cell is in the last column
    if (end > first) row._reserveLike(cols[end - 1], this.lastStyles);
    for (let i = first; i < end; i++) {
      const type = types[i];
      const id = styles[i];
      const {style, isDate} = styleCache[id] || this.styleOf(id);
      let value = null;
      // almost all the cells. The others have a method of their own: the code that a runtime makes of a long one takes
      // it more time
      if (special || type >= XML) {
        value = special ? undefined : this.valueOfOther(i, type, formula);
        if (type & FORMULA) formula++;
      } else if (type === SHARED) {
        value = sharedStrings ? sharedStrings.getString(values[i]) : undefined;
        if (typeof value === 'object' && value !== null) value = undefined;
      } else if (type === NUMBER) {
        value = isDate ? this.toDate(values[i], id) : values[i];
      } else if (type === BOOLEAN) {
        value = values[i] !== 0;
      } else if (!id) {
        continue;
      }
      if (value === undefined) this.putModel(row, i, number, type & FORMULA ? formula - 1 : formula);
      else row._setLike(cols[i], value, style || Cell.EMPTY_STYLE);
    }

    row._trim();
    if (ends[k] > first) {
      this.lastStyles = row._styles;
      row._sharesStyles = true;
    }

    const attributes = this.attributes.get(k);
    if (attributes) {
      if (attributes.height) row.height = attributes.height;
      if (attributes.hidden) row.hidden = true;
      row._setOutline(attributes.outlineLevel, attributes.collapsed);
      if (this.autoRows.has(k)) row._keepAuto();
      if (attributes.style) row.style = JSON.parse(attributes.style);
      if (attributes.named) row.style[Cell.NAMED] = {...attributes.named, parts: {...row.style}};
    }
    return row;
  }
}

// parses a sheet whose rows are in `packed`, not in the XML
class FastReadWorksheetXform extends WorksheetXform {
  constructor(options) {
    super(options);
    this.map.sheetData = {
      reset() {},
      parseOpen() {},
      parseText() {},
      parseClose: () => false,
      model: [],
      reconcile: (rows, reconcileOptions) => {
        if (this.packed) rows.lazy = new LazyRows(this.packed, reconcileOptions);
      },
    };
  }

  reconcile(model, options) {
    this.packed = this.ignoreNodes.includes('sheetData') ? null : model.packed;
    delete model.packed;
    model.rows = [];
    super.reconcile(model, options);
  }
}

// Gives the bytes of a file in the zip, by its name. An engine leaves out what the models do not need
const unpacker = bytes => {
  let entries;
  return async name => {
    // not before: a browser has no zlib
    const zip = require('../engine/zip');
    if (!entries) entries = new Map(zip.list(bytes).map(entry => [entry.name, entry]));
    const data = await zip.unpack(entries.get(name));
    // what is not compressed is a piece of the zip, that belongs to the user
    return entries.get(name).method === 0 ? Buffer.from(data) : data;
  };
};

// The zip with the names of part-names.js
const rename = (bytes, {names, contents, removed}) => {
  const zip = require('../engine/zip');
  const oldName = ({name}) => name.replace(/^\//, '');
  const entries = zip.list(bytes);
  return zip.build(
    (removed ? entries.filter(entry => !removed.has(oldName(entry))) : entries).map(entry => {
      const old = oldName(entry);
      const name = names.get(old) || old;
      const data = contents.get(name);
      if (!data) return {...entry, name, data: [entry.data]};
      return {name, method: 0, crc: zip.crc32(data), size: data.length, data: [data]};
    })
  );
};

module.exports = {ReadStrings, FastReadWorksheetXform, LazyRows, unpacker, rename};
