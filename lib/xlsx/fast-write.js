// From the rows of a worksheet to the packed columns that an engine writes.
// Plain values go straight to the columns. Every other cell goes through the CellXform of
// ExcelJS, and the engine copies the XML that comes out.
const Enums = require('../doc/enums');
const Cell = require('../doc/cell');
const Range = require('../doc/range');
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const XmlStream = require('../utils/xml-stream');
const ZipStream = require('../utils/zip-stream');
const toBytes = require('../utils/to-bytes');
const {EMPTY, NUMBER, SHARED, BOOLEAN, XML, RESULT, FORMULA} = require('../engine/types');
const WorksheetXform = require('./xform/sheet/worksheet-xform');
// most workbooks need none of them
const lazy = require('../utils/lazy')({
  // a file with pictures
  Zip: () => require('../engine/zip'),
  // special cells
  CellXform: () => require('./xform/sheet/cell-xform'),
  cellXform: () => new lazy.CellXform(),
  // rich text
  sharedStringXform: () => new (require('./xform/strings/shared-string-xform'))(),
});

const {ValueType} = Enums;

// A cell whose XML comes from CellXform, or a merged one
const isSpecial = value =>
  typeof value === 'object' && value instanceof Cell && (value._val !== undefined || !!value._comment);

const countSpecial = worksheets => {
  let count = 0;
  worksheets.forEach(({rows}) => {
    if (!rows.worksheet._hasSpecial) return;
    rows.worksheet._rows.forEach(row => {
      if (!row) return;
      const slots = row._slots;
      for (let i = 0; i < slots.length; i++) if (isSpecial(slots[i])) count++;
    });
  });
  return count;
};

// how many strings StringTable knows when the engine can look for the others
const FEW = 1024;
// and how many characters it leaves to the engine: repeated strings take memory
const MANY = 1 << 24;
// how many strings it joins at once
const SOME = 4096;

const setLengths = (lengths, from, list) => {
  for (let i = 0; i < list.length; i++) lengths[from + i] = list[i] === null ? 0 : list[i].length;
};

// Same job as SharedStringsXform when writing. A Map with many strings is slow, and most tables
// have either few different strings or strings that are all different. So this looks only for the
// first ones, and the engine finds the others that are there more than once (`hasRepeats`).
// The XML of the special cells has the final index, so this waits until the last one is done.
//
// An engine that takes the strings joined gives its function for that. Then this joins them while they come: one list
// of all of them is so big that V8 keeps it, and what it was before it grew, until the next big collection.
class StringTable {
  constructor(nSpecial, joinPieces) {
    this.hasRepeats = false;
    // gives the XML of a text that has phonetic ones. See keep/cells.js
    this.phonetics = undefined;
    this._special = nSpecial;
    this._left = 0; // characters that are left to the engine
    this.count = 0;
    this._some = []; // the last strings, null for rich text
    this._size = joinPieces ? SOME : Infinity; // of this list
    this._n = 0; // how many of them are new. The others are in `_pieces` already
    this._joined = 0; // how many these are
    this._pieces = [];
    // of the strings in `_pieces`, SOME in each. One array that grows leaves its old ones to the garbage collector
    this._lengths = [];
    this._joinPieces = joinPieces;
    this.rich = new Map(); // index => xml
    this._index = new Map();
    this._richIndex = new Map();
  }

  get uniqueCount() {
    return this._joined + this._n;
  }

  // all the strings
  get list() {
    const last = this._n === this._some.length ? this._some : this._some.slice(0, this._n);
    if (!this._joined) return last;
    const list = [];
    const lengths = this._allLengths([]);
    let piece = 0;
    let at = 0;
    for (let i = 0; i < this._joined; i++) {
      if (at === this._pieces[piece].length) {
        piece++;
        at = 0;
      }
      const end = at + lengths[i];
      list.push(this.rich.has(i) ? null : this._pieces[piece].slice(at, end));
      at = end + 1;
    }
    return list.concat(last);
  }

  // {text, more, lengths} for the engine, or undefined if this has not joined any
  get joined() {
    if (!this._joined) return undefined;
    const {_n: n} = this;
    const last = this._some.slice(0, n);
    const [text, ...more] = n ? [...this._pieces, ...this._joinPieces(last)] : this._pieces;
    return {text, more, lengths: this._allLengths(last)};
  }

  // of all the strings, with the last ones
  _allLengths(last) {
    const all = new Uint32Array(this._joined + last.length);
    this._lengths.forEach((lengths, i) => all.set(lengths, i * SOME));
    setLengths(all, this._joined, last);
    return all;
  }

  _joinSome() {
    const {_some: some} = this;
    this._pieces.push(...this._joinPieces(some));
    const lengths = new Uint32Array(SOME);
    setLengths(lengths, 0, some);
    this._lengths.push(lengths);
    this._joined += some.length;
    this._n = 0;
  }

  // the index of a new string
  _push(text) {
    if (this._n === this._size) this._joinSome();
    this._some[this._n] = text;
    return this._joined + this._n++;
  }

  add(value) {
    return value.richText ? this.addRichText(value) : this.addText(String(value));
  }

  addText(text) {
    this.count++;
    let index = this._index.get(text);
    if (index === undefined && this.phonetics) {
      const xml = this.phonetics(text, this.phonetics.isAlone ? undefined : lazy.sharedStringXform.toXml(text));
      if (xml) {
        index = this._addXml(xml);
        this._index.set(text, index);
      }
    }
    if (index === undefined) {
      index = this._push(text);
      if (this._special > 0 || this._index.size < FEW || this._left > MANY) {
        this._index.set(text, index);
      } else {
        this.hasRepeats = true;
        this._left += text.length;
      }
    }
    return index;
  }

  // one cell less has a string
  forget() {
    this.count--;
  }

  // for a string that must have this number at the end too, before the rows of the sheets
  addFirst(value) {
    this._special++;
    const index = this.add(value);
    this._special--;
    return index;
  }

  // to call after each special cell
  specialDone() {
    this._special--;
  }

  addRichText(value) {
    this.count++;
    const xml = lazy.sharedStringXform.toXml(value);
    let index = this._richIndex.get(xml);
    if (index === undefined) {
      index = this._addXml((this.phonetics && this.phonetics(value, xml)) || xml);
      this._richIndex.set(xml, index);
    }
    return index;
  }

  _addXml(xml) {
    const index = this._push(null);
    this.rich.set(index, xml);
    return index;
  }
}

// if JSON says all about a style. Not so for objects of a class, which may have getters
const isPlain = (value, depth) => {
  switch (typeof value) {
    case 'string':
    case 'boolean':
    case 'undefined':
      return true;
    case 'number':
      return Number.isFinite(value);
    case 'object':
      break;
    default:
      return false;
  }
  if (value === null) return true;
  const prototype = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null && prototype !== Array.prototype) return false;
  if (depth <= 0) return false;
  const keys = Object.keys(value);
  for (let i = 0; i < keys.length; i++) if (!isPlain(value[keys[i]], depth - 1)) return false;
  return true;
};

// rows without a style that wait in a list
const MAX_EMPTIES = 100000;

// StylesXform.addStyleModel builds the XML of the style to find out if it is new. This asks it
// only once for each different style.
class StyleIds {
  constructor(styles) {
    this.styles = styles;
    this.shared = [new Map(), new Map()];
    this.json = new Map();
    // what a row without a style has, and the style objects of these rows while no date asked for them
    this.empty = undefined;
    this.empties = [];
  }

  // the type of the value matters only for dates: they get a default format
  static key(style, type) {
    return (type === ValueType.Date ? 'd' : 'n') + JSON.stringify(style);
  }

  // for a SharedStyle
  addShared(style, type) {
    const map = this.shared[type === ValueType.Date ? 1 : 0];
    let id = map.get(style);
    if (id === undefined) {
      id = this._add(Object.assign({}, style), type, true);
      map.set(style, id);
    }
    return id;
  }

  // for a style object that the user can have. ExcelJS does not look twice at the same object
  addStyleModel(style, type) {
    const {weakMap} = this.styles;
    if (!style || !weakMap) return this.styles.addStyleModel(style, type);
    const isRow = type === undefined && Cell.isEmptyStyle(style);
    if (isRow) {
      // a row without a style, as most of them
      if (this.empty === undefined) this.empty = this._add(style, type);
      if (this.empties) {
        this.empties.push(style);
        // the rows of a stream are gone after they are written, and this list must not keep a part of each
        if (this.empties.length === MAX_EMPTIES) this._forgetEmpties(weakMap);
        return this.empty;
      }
    } else if (this.empties && type === ValueType.Date && Cell.isEmptyStyle(style)) {
      // ExcelJS gives it the style of a row that has the same object. This is the first one that can have it
      this._forgetEmpties(weakMap);
    }
    let id = weakMap.get(style);
    if (id === undefined) {
      id = isRow ? this.empty : this._add(style, type, true);
      weakMap.set(style, id);
    }
    return id;
  }

  // undefined if nobody asked for the style of this row
  addRowStyle(style) {
    if (style !== undefined || !this.styles.weakMap) return this.addStyleModel(style || {});
    if (this.empty === undefined) this.empty = this._add({});
    return this.empty;
  }

  // from now on the map has them, as in ExcelJS
  _forgetEmpties(weakMap) {
    this.empties.forEach(empty => weakMap.set(empty, this.empty));
    this.empties = undefined;
  }

  // `isNew` if the styles do not know this object
  _add(style, type, isNew) {
    if (style && (style[Cell.NAMED] || !isPlain(style, 5))) return this.styles.addStyleModel(style, type);
    const key = StyleIds.key(style, type);
    let id = this.json.get(key);
    if (id === undefined) {
      id = isNew ? this.styles.addNewStyle(style, type) : this.styles.addStyleModel(style, type);
      this.json.set(key, id);
    }
    return id;
  }
}

const attribute = (name, value) =>
  ` ${name}="${typeof value === 'number' ? value : utils.xmlEncode(value.toString())}"`;

const render = model => {
  const {cellXform} = lazy;
  const text = cellXform.quickXml(model);
  if (text) return text;
  const xmlStream = new XmlStream();
  cellXform.render(xmlStream, model);
  return xmlStream.xml;
};

// Takes rows and gives the packed columns. A worksheet gives all its rows at once. WorksheetWriter
// gives them one at a time, and ExcelJS makes the XML of each one before it sees the next
// (`isStream`). `take` gives the columns up to then and starts new ones
// characters that a stream collects
const FULL_TEXT = 1 << 24;
// not the style of a cell
const NO_STYLE = {};

// most sheets fill their arrays, and another view of one takes longer than to look at its length
const upTo = (array, n) => (n === array.length ? array : array.subarray(0, n));

// Most sheets have none, and a workbook may have many small sheets
const NO_ATTRIBUTES = {rows: [], texts: []};

class SheetPacker {
  constructor(worksheet, options, styleIds, isStream) {
    this.worksheet = worksheet;
    this.options = {...options, styles: styleIds, isStream};
    this.isStream = isStream;
    this._styleIds = styleIds;
    // what came with a file: {cells, rows}. See keep/cells.js
    this._keep = (!isStream && options.keep) || undefined;
    // The plain formulas that are gone. A shared formula can still have one as its master
    this._gone = [];
    // most cells have the style of the one before them
    this._last = {style: NO_STYLE, isDate: false, id: 0};
    // where the rows and the cells start, in the arrays of a block
    this._row = 0;
    this._cell = 0;
  }

  // makes room for so many
  start(nRows, nCells) {
    this._r = 0;
    this._i = 0;
    this._rows = new Uint32Array(nRows);
    this._ends = new Uint32Array(nRows);
    this._spans = new Uint32Array(nRows * 2);
    this._attributes = NO_ATTRIBUTES;
    // there are 16384 columns
    this._cols = new Uint16Array(nCells);
    this._types = new Uint8Array(nCells);
    this._values = new Float64Array(nCells);
    this._styles = new Uint32Array(nCells);
    this._special = []; // models, or the XML of them for a stream
    this._strings = [];
    this._formulas = new Map(); // position of the cell => text, or null if it is in `special` now
    this._length = 0; // of the texts, only for a stream
  }

  // the same, in the arrays of a block
  startIn(block, nRows, nCells) {
    const [row, cell] = block.take(nRows, nCells);
    this._block = block;
    this._r = this._row = row;
    this._i = this._cell = cell;
    this._rows = block.rows;
    this._ends = block.ends;
    this._spans = block.spans;
    this._attributes = NO_ATTRIBUTES;
    this._cols = block.cols;
    this._types = block.types;
    this._values = block.values;
    this._styles = block.styles;
    this._special = [];
    this._strings = [];
    this._formulas = new Map();
    this._length = 0;
  }

  get isEmpty() {
    return !this._r;
  }

  // How many rows to make room for with so many cells: a bit more than the rows until now would need
  rowsFor(nCells) {
    if (!this._i) return nCells;
    return Math.min(nCells, Math.ceil((nCells * this._r * 1.25) / this._i) + 16);
  }

  // all the texts go to the engine as one string, that has a limit
  hasRoom(row) {
    if (this._length > FULL_TEXT) return false;
    return this._r < this._rows.length && this._i + row._slots.length <= this._cols.length;
  }

  // The master of a shared formula must be a model too, and ExcelJS wants it before its clones.
  // It was a plain formula until now
  _moveMaster(address, sheetRow, r, i) {
    const {row, col} = colCache.decodeAddress(address);
    const {_rows: rows, _ends: ends, _cols: cols, _types: types} = this;
    if (this.isStream && row < rows[0]) {
      this._findGone(address, row * 16384 + col);
      return;
    }
    let k = this._row;
    for (let high = r; k < high; ) {
      const middle = (k + high) >> 1;
      if (rows[middle] < row) k = middle + 1;
      else high = middle;
    }
    if (rows[k] !== row) return;
    const end = k === r ? i : ends[k] + this._cell;
    for (let at = (k > this._row ? ends[k - 1] : 0) + this._cell; at < end; at++) {
      if (cols[at] === col && types[at] & FORMULA) {
        if (this.isStream && k !== r) {
          // too late for a model: ExcelJS made the XML of this row before
          this.options.formulae[address] = {address, formula: this._formulas.get(at)};
          return;
        }
        const {model} = (this.isStream ? sheetRow : this.worksheet.getRow(row)).getCell(col);
        lazy.cellXform.prepare(model, this.options);
        types[at] = XML;
        this._values[at] = this._special.push(model) - 1;
        this._formulas.set(at, null);
        return;
      }
    }
  }

  // the XML of the master is gone, but its clones can still get their formula from it
  _findGone(address, key) {
    const block = this._gone.find(({keys}) => keys[keys.length - 1] >= key);
    const k = block ? block.keys.indexOf(key) : -1;
    if (k < 0) return;
    const {text, ends} = block;
    this.options.formulae[address] = {address, formula: text.slice(k ? ends[k - 1] : 0, ends[k])};
  }

  // Keeps the formulas of these rows as one text: many small strings take memory and time
  _keepFormulas() {
    const {_rows: rows, _ends: rowEnds, _cols: cols, _formulas: formulas} = this;
    const texts = [];
    const keys = new Float64Array(formulas.size); // row * 2^14 + column
    const ends = new Uint32Array(formulas.size);
    let length = 0;
    let r = 0;
    formulas.forEach((formula, i) => {
      // this one is a model by now
      if (formula === null) return;
      while (rowEnds[r] <= i) r++;
      const n = texts.push(formula) - 1;
      keys[n] = rows[r] * 16384 + cols[i];
      length += formula.length;
      ends[n] = length;
    });
    const n = texts.length;
    if (!n) return;
    const text = texts.join('');
    this._gone.push({keys: keys.subarray(0, n), ends: ends.subarray(0, n), text});
    // all of them at once: to look at each formula takes time
    const {written} = this.options;
    if (written) written.add(text);
  }

  _addSpecial(model, row, r, i) {
    const {sharedFormula} = model;
    if (sharedFormula && !model.formula && !this.options.formulae[sharedFormula]) {
      this._moveMaster(sharedFormula, row, r, i);
    }
    lazy.cellXform.prepare(model, this.options);
    return this._special.push(model) - 1;
  }

  // Most rows have none. This is not in `add`, because the engines of JavaScript make good code only of what is
  // not too long: with these few lines there, a big export took 15% longer
  _addAttributes(row, r, styleId) {
    const extras = this._keep && this._keep.rows.get(row._number);
    const {height, _hidden: hidden, _outlineLevel: level, _isCollapsed: isCollapsed} = row;
    if (!(height || hidden || styleId || level || isCollapsed || extras)) return;
    let after = level ? attribute('outlineLevel', level) : '';
    if (isCollapsed) after += ' collapsed="1"';
    if (extras) for (const name of Object.keys(extras)) after += attribute(name, extras[name]);
    if (this._attributes === NO_ATTRIBUTES) this._attributes = {rows: [], texts: []};
    const {rows, texts} = this._attributes;
    rows.push(r - this._row);
    texts.push(
      (height ? attribute('ht', height) + (row._hasAutoHeight ? '' : ' customHeight="1"') : '') + (hidden ? ' hidden="1"' : ''),
      styleId ? ` s="${styleId}" customFormat="1"` : '',
      after
    );
  }

  // Most cells are a text or a number. `add` has only these: the engines of JavaScript take long to make good code
  // of a function that does all
  add(row) {
    const slots = row._slots;
    const n = slots.length;
    let min = 0;
    while (min < n && slots[min] === undefined) min++;
    if (min === n && !row._isKept) return;

    const {_styleIds: styleIds, _last: last} = this;
    const {_cols: cols, _types: types, _values: values, _styles: styles} = this;
    const {sharedStrings, date1904} = this.options;
    const isShared = !!sharedStrings;
    const r = this._r;
    let i = this._i;
    const special = this._special.length;
    const {_strings: strings} = this;
    const string = strings.length;
    this._firstSpecial = special;

    this._rows[r] = row._number;
    this._addAttributes(row, r, styleIds.addRowStyle(row._style));

    let max = 0;
    for (let c = min; c < n; c++) {
      let value = slots[c];
      if (value === undefined) continue;
      max = c + 1;

      let style;
      // most values are not objects, and `instanceof` takes longer than this
      if (typeof value === 'object' && value instanceof Cell) {
        if (value._val !== undefined || value._comment) {
          i = this._addCell(value, row, r, i, c);
          continue;
        }
        style = value._style;
        value = value._raw;
      } else {
        style = row._styles[c];
      }

      const isText = typeof value === 'string';
      if (isText || (typeof value === 'number' && Number.isFinite(value))) {
        if (style !== last.style || last.isDate) this._useStyle(style, isText ? ValueType.String : ValueType.Number);
        cols[i] = c + 1;
        styles[i] = last.id;
        if (isText) {
          types[i] = isShared ? SHARED : RESULT;
          value = isShared ? sharedStrings.addText(value) : strings.push(value) - 1;
        } else {
          types[i] = NUMBER;
        }
        values[i++] = value;
      } else if (value instanceof Date && Number.isFinite(value.getTime())) {
        if (style !== last.style || !last.isDate) this._useStyle(style, ValueType.Date);
        cols[i] = c + 1;
        types[i] = NUMBER;
        styles[i] = last.id;
        const days = utils.dateToExcel(value, date1904);
        // most dates are later, so nobody has to look at their format
        values[i++] = days < 61 ? utils.numberOf(days, date1904, style.numFmt || utils.DATE_FORMAT) : days;
      } else {
        i = this._addOther(value, style, row, r, i, c);
      }
    }

    if (this.isStream) this._finishRow(i, special, string);
    this._ends[r] = i - this._cell;
    if (max) {
      this._spans[r * 2] = min + 1;
      this._spans[r * 2 + 1] = max;
    }
    this._i = i;
    this._r++;
  }

  // Right after `add`, and only if a formula fills some cells: their texts are not shared ones. See filled-cells.js.
  // Nothing in `add` asks for this, because it would take time there
  fill(row) {
    const {_types: types, _values: values, _cols: cols, _strings: strings} = this;
    const {filled, sharedStrings} = this.options;
    const r = this._r - 1;
    if (r < this._row || this._rows[r] !== row._number || row._number > filled.last) return;
    for (let i = (r > this._row ? this._ends[r - 1] : 0) + this._cell; i < this._i; i++) {
      if (types[i] !== SHARED || !filled.has(row._number, cols[i])) continue;
      const slot = row._slots[cols[i] - 1];
      const text = slot instanceof Cell ? slot._raw : slot;
      // not the last value of a formula that is lost
      if (typeof text !== 'string') continue;
      types[i] = RESULT;
      values[i] = strings.push(text) - 1;
      sharedStrings.forget();
      if (this.isStream) this._length += text.length;
    }
  }

  // puts the id of the style in `_last`
  _useStyle(style, type) {
    const {_last: last, _styleIds: styleIds} = this;
    if (style instanceof Cell.SharedStyle) {
      last.style = style;
      last.isDate = type === ValueType.Date;
      last.id = styleIds.addShared(style, type);
    } else {
      // the user can change it before the next cell
      last.style = NO_STYLE;
      last.isDate = false;
      last.id = styleIds.addStyleModel(style, type);
    }
  }

  // These three add the cell in column `c`, and give the place of the next one

  // one whose XML comes from CellXform, or a merged one
  _addCell(cell, row, r, i, c) {
    const {sharedStrings, merges} = this.options;
    const {type} = cell;
    if (type === ValueType.Merge && !cell._comment && !cell._val.model.covered) {
      if (sharedStrings) sharedStrings.specialDone();
      merges.addCell(cell._val.model.master, row._number, c + 1);
      this._cols[i] = c + 1;
      this._types[i] = EMPTY;
      this._styles[i] = this._styleIds.addStyleModel(cell.style, type);
      return i + 1;
    }
    const {model} = cell;
    if (this._keep) model.extras = this._keep.cells.get(model.address);
    this._addXml(model, row, r, i, c);
    if (sharedStrings) sharedStrings.specialDone();
    return i + 1;
  }

  _addXml(model, row, r, i, c) {
    this._values[i] = this._addSpecial(model, row, r, i);
    this._cols[i] = c + 1;
    this._types[i] = XML;
    return i + 1;
  }

  _addOther(value, style, row, r, i, c) {
    const {sharedStrings, date1904, sheetNames} = this.options;
    let type = 0;
    if (typeof value === 'object' && value instanceof Cell.PlainFormula) {
      const found = sheetNames && sheetNames.look(value.formula);
      const known = value.result === Cell.EMPTY_TEXT ? '' : value.result;
      // Excel finds the result if a sheet is gone
      const result = found && found.isLost ? undefined : known;
      if (result === null || result === undefined) {
        type = FORMULA;
      } else if (typeof result === 'string') {
        type = FORMULA + RESULT;
      } else if ((typeof result === 'number' || result instanceof Date) && Number.isFinite(+result)) {
        type = FORMULA + NUMBER;
      } else if (typeof result === 'boolean') {
        type = FORMULA + BOOLEAN;
      } else {
        // CellXform looks at it again
        if (found && found.isUnsure) sheetNames.count.unsure--;
        return this._addXml(row.getCell(c + 1).model, row, r, i, c);
      }
      this._formulas.set(i, found ? found.text : value.formula);
      value = result === undefined ? null : result;
    }

    let valueType;
    // of a number, a date or a boolean
    let amount = 0;
    switch (typeof value) {
      case 'string':
        type = type || (sharedStrings ? SHARED : RESULT);
        valueType = ValueType.String;
        break;
      case 'number':
        type = type || NUMBER;
        valueType = ValueType.Number;
        amount = value;
        break;
      case 'boolean':
        type = type || BOOLEAN;
        valueType = ValueType.Boolean;
        amount = +value;
        break;
      default:
        type = type || (value === null ? EMPTY : NUMBER);
        valueType = value === null ? ValueType.Null : ValueType.Date;
        if (value !== null) amount = utils.toNumber(value, date1904, style.numFmt || utils.DATE_FORMAT);
    }

    // CellXform knows what to write
    if (!Number.isFinite(amount)) return this._addXml(row.getCell(c + 1).model, row, r, i, c);

    const {_last: last} = this;
    if (style !== last.style || last.isDate !== (valueType === ValueType.Date)) this._useStyle(style, valueType);
    const {id} = last;
    if (type === EMPTY && !id) return i;

    this._cols[i] = c + 1;
    this._types[i] = type;
    this._styles[i] = id;
    if (type === SHARED) this._values[i] = sharedStrings.addText(value);
    else if ((type & ~FORMULA) === RESULT) this._values[i] = this._strings.push(value) - 1;
    else if (value !== null) this._values[i] = amount;
    return i + 1;
  }

  // from now on nothing changes the XML of this row
  _finishRow(end, special, string) {
    const {_special: list, _strings: strings, _formulas: formulas, _types: types} = this;
    for (let k = special; k < list.length; k++) {
      list[k] = render(list[k]);
      this._length += list[k].length;
    }
    for (let k = string; k < strings.length; k++) this._length += strings[k].length;
    if (!formulas.size) return;
    for (let k = this._i; k < end; k++) {
      if (!(types[k] & FORMULA)) continue;
      this._length += (formulas.get(k) || '').length;
    }
  }

  // forgets what an error left of a row
  undo() {
    const {_attributes: {rows, texts}, _formulas: formulas, _r: r, _i: i} = this;
    if (rows.length && rows[rows.length - 1] === r - this._row) {
      rows.pop();
      texts.length -= 3;
    }
    [...formulas.keys()].forEach(at => at >= i && formulas.delete(at));
    this._special.length = this._firstSpecial;
  }

  take() {
    const {_r: r, _i: i} = this;
    if (this.isStream && this._formulas.size) this._keepFormulas();
    if (this._block) {
      return {
        block: this._block,
        place: [this._row, r - this._row, this._cell, i - this._cell],
        attributes: this._attributes,
        xml: this._special.map(render),
        strings: this._strings,
        formulas: [...this._formulas.values()].filter(formula => formula !== null),
      };
    }
    return {
      rows: upTo(this._rows, r),
      ends: upTo(this._ends, r),
      spans: upTo(this._spans, r * 2),
      attributes: this._attributes,
      cols: upTo(this._cols, i),
      types: upTo(this._types, i),
      values: upTo(this._values, i),
      styles: upTo(this._styles, i),
      // the master of a shared formula knows its range only when all the cells are prepared
      xml: this.isStream ? this._special : this._special.map(render),
      strings: this._strings,
      formulas: [...this._formulas.values()].filter(formula => formula !== null),
    };
  }
}

// What the file has in place of a formula, or undefined if it stays. See keep/lost-formulas.js
const lastValueOf = ({worksheet, options}, {formula, result}, row, c) => {
  const {sheetNames, lostFormulas} = options;
  // a sheet with a new name can have the one of a sheet that is gone
  if (!sheetNames && !lostFormulas.canHave(formula)) return undefined;
  const value = result === Cell.EMPTY_TEXT ? '' : result;
  // CellXform looks at the other ones
  if (value === undefined || value === null || (typeof value === 'object' && !(value instanceof Date))) return undefined;
  if (!Number.isFinite(+value) && typeof value !== 'string') return undefined;
  if (!lazy.CellXform.isLost(formula, options)) return undefined;
  // only a special cell has the formula of another one
  const isShared = worksheet._hasSpecial;
  const address = isShared || lostFormulas.isOpen ? colCache.n2l(c + 1) + row._number : undefined;
  if (isShared) lazy.CellXform.loseFormula({address, formula}, options);
  lostFormulas.add(address, formula);
  return value;
};

// Almost no workbook needs this. The class of all others stays as it is, because each line in it takes time there
class LosingPacker extends SheetPacker {
  _addOther(value, style, row, r, i, c) {
    const isFormula = typeof value === 'object' && value instanceof Cell.PlainFormula;
    const last = isFormula ? lastValueOf(this, value, row, c) : undefined;
    return super._addOther(last === undefined ? value : last, style, row, r, i, c);
  }
}

// how many rows and cells to make room for
const sizeOf = worksheet => {
  let nRows = 0;
  let nCells = 0;
  worksheet._rows.forEach(row => {
    if (row && (row._slots.length || row._isKept)) {
      nRows++;
      nCells += row._slots.length;
    }
  });
  return [nRows, nCells];
};

// sheets with no more rows and cells than these
const SMALL_ROWS = 16;
const SMALL_CELLS = 128;
const isSmall = ([nRows, nCells]) => nRows <= SMALL_ROWS && nCells <= SMALL_CELLS;

// The arrays of all the small sheets of a workbook. For a sheet with some cells, to make seven arrays and to give
// them to the engine takes longer than all the rest
class Block {
  // undefined if there are not many
  static of(worksheets) {
    let count = 0;
    let rows = 0;
    let cells = 0;
    worksheets.forEach(worksheet => {
      if (worksheet._rows.length > SMALL_ROWS) return;
      const size = sizeOf(worksheet);
      if (!isSmall(size)) return;
      count++;
      rows += size[0];
      cells += size[1];
    });
    return count > 1 ? new Block(rows, cells) : undefined;
  }

  constructor(nRows, nCells) {
    this.rows = new Uint32Array(nRows);
    this.ends = new Uint32Array(nRows);
    this.spans = new Uint32Array(nRows * 2);
    this.cols = new Uint16Array(nCells);
    this.types = new Uint8Array(nCells);
    this.values = new Float64Array(nCells);
    this.styles = new Uint32Array(nCells);
    this._row = 0;
    this._cell = 0;
  }

  hasRoom(nRows, nCells) {
    return this._row + nRows <= this.rows.length && this._cell + nCells <= this.cols.length;
  }

  // the first row and the first cell of the next sheet
  take(nRows, nCells) {
    const place = [this._row, this._cell];
    this._row += nRows;
    this._cell += nCells;
    return place;
  }
}

const packSheet = (worksheet, options, styleIds, block) => {
  const size = sizeOf(worksheet);
  const Packer = options.lostFormulas ? LosingPacker : SheetPacker;
  const packer = new Packer(worksheet, options, styleIds, false);
  if (block && worksheet._rows.length <= SMALL_ROWS && isSmall(size) && block.hasRoom(...size)) {
    packer.startIn(block, ...size);
  } else {
    packer.start(...size);
  }
  // a formula that fills cells is a special one, and `sizeOf` has made all the rows
  if (worksheet._hasSpecial) {
    worksheet._rows.forEach(row => {
      if (!row) return;
      packer.add(row);
      if (packer.options.filled) packer.fill(row);
    });
  } else {
    worksheet._rows.forEach(row => {
      if (row) packer.add(row);
    });
  }
  return packer.take();
};

// what Worksheet.model says about the rows, without the models of the rows
const dimensionsOf = worksheet => {
  const dimensions = new Range();
  worksheet._rows.forEach(row => {
    if (!row) return;
    const slots = row._slots;
    let min = 0;
    let max = slots.length;
    while (min < max && slots[min] === undefined) min++;
    while (max > min && slots[max - 1] === undefined) max--;
    if (max > min) dimensions.expand(row._number, min + 1, row._number, max);
    else if (row.height) dimensions.expand(row._number, 0, row._number, 0);
  });
  return dimensions;
};

const SHEET_DATA = '<sheetData/>';

// `model.rows` is {worksheet} here, and gets the packed sheet
class FastWorksheetXform extends WorksheetXform {
  // `worksheets` are those to prepare
  constructor(worksheets = []) {
    super();
    const block = Block.of(worksheets);
    this.map.sheetData = {
      prepare(rows, options) {
        if (!options.styleIds) options.styleIds = new StyleIds(options.styles);
        rows.sheet = packSheet(rows.worksheet, options, options.styleIds, block);
      },
      render(xmlStream) {
        xmlStream.writeXml(SHEET_DATA);
      },
    };
  }
}

// Same interface as ZipWriter, but the engine makes the file
class FastZipWriter extends ZipStream.ZipWriter {
  constructor(engine, level) {
    super();
    this.engine = engine;
    this.level = level;
    this.parts = [];
    this.index = new Map();
  }

  // as in ZipBuilder, the last file with a name takes the place of the first
  _add(name, data) {
    if (!this.index.has(name)) this.index.set(name, this.parts.length);
    this.parts[this.index.get(name)] = {name, data};
  }

  append(data, {name, base64}) {
    if (base64) data = Buffer.from(data, 'base64');
    else if (typeof data !== 'string') data = toBytes(data);
    this._add(name, data);
  }

  appendSheet(xml, {sheet}, {name}) {
    const at = xml.indexOf(SHEET_DATA);
    const isEmpty = sheet.block ? !sheet.place[1] : !sheet.rows.length;
    const head = xml.slice(0, at) + (isEmpty ? SHEET_DATA : '<sheetData>');
    const tail = (isEmpty ? '' : '</sheetData>') + xml.slice(at + SHEET_DATA.length);
    this._add(name, {head, tail, sheet});
  }

  appendStrings(strings, {name}) {
    this._add(name, {strings});
  }

  // Calls back if the file `name` does not get this crc. The engine calculates it anyway
  expect(name, sum, callback) {
    if (!this.expected) this.expected = [];
    this.expected.push({name, sum, callback});
  }

  generate() {
    const written = this.engine.write(this.parts, this.level);
    return this.expected ? this._compare(written) : written;
  }

  async _compare(written) {
    const content = await written;
    const sums = lazy.Zip.sumsOf(content);
    this.expected.forEach(({name, sum, callback}) => sums.get(name) !== sum && callback());
    return content;
  }
}

// the compression level for the `zip` option, or undefined if only ZipBuilder knows what to do
const levelOf = zip => {
  const {compression, compressionOptions, ...others} = zip || {};
  if (Object.keys(others).length) return undefined;
  if (compression === 'STORE') return 0;
  if (compression && compression !== 'DEFLATE') return undefined;
  const {level} = compressionOptions || {};
  if (!level) return 6; // ZipBuilder does the same for 0
  return Number.isInteger(level) && level >= 1 && level <= 9 ? level : undefined;
};

module.exports = {StringTable, StyleIds, SheetPacker, Block, countSpecial, FastWorksheetXform, FastZipWriter, levelOf, dimensionsOf};
