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
const {EMPTY, NUMBER, SHARED, BOOLEAN, XML, RESULT, FORMULA} = require('../engine/types');
const WorksheetXform = require('./xform/sheet/worksheet-xform');
const CellXform = require('./xform/sheet/cell-xform');
const SharedStringXform = require('./xform/strings/shared-string-xform');

const {ValueType} = Enums;

// A cell whose XML comes from CellXform, or a merged one
const isSpecial = value =>
  typeof value === 'object' && value instanceof Cell && (value._val !== undefined || !!value._comment);

const countSpecial = worksheets => {
  let count = 0;
  worksheets.forEach(({rows}) => {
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

// Same job as SharedStringsXform when writing. A Map with many strings is slow, and most tables
// have either few different strings or strings that are all different. So this looks only for the
// first ones, and the engine finds the others that are there more than once (`hasRepeats`).
// The XML of the special cells has the final index, so this waits until the last one is done.
class StringTable {
  constructor(nSpecial) {
    this.hasRepeats = false;
    // gives the XML of a text that has phonetic ones. See keep/cells.js
    this.phonetics = undefined;
    this._special = nSpecial;
    this._left = 0; // characters that are left to the engine
    this.count = 0;
    this.list = []; // null for rich text
    this.rich = new Map(); // index => xml
    this._index = new Map();
    this._richIndex = new Map();
    this._xform = new SharedStringXform();
  }

  get uniqueCount() {
    return this.list.length;
  }

  add(value) {
    return value.richText ? this.addRichText(value) : this.addText(String(value));
  }

  addText(text) {
    this.count++;
    let index = this._index.get(text);
    if (index === undefined && this.phonetics) {
      const xml = this.phonetics(text, this._xform.toXml(text));
      if (xml) {
        index = this._addXml(xml);
        this._index.set(text, index);
      }
    }
    if (index === undefined) {
      index = this.list.length;
      this.list.push(text);
      if (this._special > 0 || this._index.size < FEW || this._left > MANY) {
        this._index.set(text, index);
      } else {
        this.hasRepeats = true;
        this._left += text.length;
      }
    }
    return index;
  }

  // to call after each special cell
  specialDone() {
    this._special--;
  }

  addRichText(value) {
    this.count++;
    const xml = this._xform.toXml(value);
    let index = this._richIndex.get(xml);
    if (index === undefined) {
      index = this._addXml((this.phonetics && this.phonetics(value, xml)) || xml);
      this._richIndex.set(xml, index);
    }
    return index;
  }

  _addXml(xml) {
    const index = this.list.length;
    this.list.push(null);
    this.rich.set(index, xml);
    return index;
  }
}

// if JSON says all about a style. Not so for objects of a class, which may have getters
const isPlain = (value, depth) => {
  if (typeof value === 'number') return Number.isFinite(value);
  if (typeof value !== 'object') return typeof value !== 'bigint' && typeof value !== 'function' && typeof value !== 'symbol';
  if (value === null) return true;
  const prototype = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null && prototype !== Array.prototype) return false;
  return depth > 0 && Object.keys(value).every(key => isPlain(value[key], depth - 1));
};

// StylesXform.addStyleModel builds the XML of the style to find out if it is new. This asks it
// only once for each different style.
class StyleIds {
  constructor(styles) {
    this.styles = styles;
    this.shared = [new Map(), new Map()];
    this.json = new Map();
    this.empty = undefined;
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
      id = this._add(Object.assign({}, style), type);
      map.set(style, id);
    }
    return id;
  }

  // for a style object that the user can have. ExcelJS does not look twice at the same object
  addStyleModel(style, type) {
    const {weakMap} = this.styles;
    if (!style || !weakMap) return this.styles.addStyleModel(style, type);
    let id = weakMap.get(style);
    if (id === undefined) {
      if (type === undefined && Cell.isEmptyStyle(style)) {
        // a row without a style. It must be in the map too: a cell may have the same object
        if (this.empty === undefined) this.empty = this._add(style, type);
        id = this.empty;
      } else {
        id = this._add(style, type);
      }
      weakMap.set(style, id);
    }
    return id;
  }

  _add(style, type) {
    if (style && (style[Cell.NAMED] || !isPlain(style, 5))) return this.styles.addStyleModel(style, type);
    const key = StyleIds.key(style, type);
    let id = this.json.get(key);
    if (id === undefined) {
      id = this.styles.addStyleModel(style, type);
      this.json.set(key, id);
    }
    return id;
  }
}

const attribute = (name, value) => ` ${name}="${utils.xmlEncode(value.toString())}"`;

const render = (cellXform, model) => {
  const xmlStream = new XmlStream();
  cellXform.render(xmlStream, model);
  return xmlStream.xml;
};

// Takes rows and gives the packed columns. A worksheet gives all its rows at once. WorksheetWriter
// gives them one at a time, and ExcelJS makes the XML of each one before it sees the next
// (`isStream`). `take` gives the columns up to then and starts new ones
// characters that a stream collects
const FULL_TEXT = 1 << 24;

class SheetPacker {
  constructor(worksheet, options, styleIds, isStream) {
    this.worksheet = worksheet;
    this.options = Object.assign({}, options, {styles: styleIds, isStream});
    this.isStream = isStream;
    this._styleIds = styleIds;
    this._cellXform = new CellXform();
    // what came with a file: {cells, rows}. See keep/cells.js
    this._keep = (!isStream && options.keep) || undefined;
    this._letters = [];
    // The plain formulas that are gone. A shared formula can still have one as its master
    this._gone = [];
    // most cells have the style of the one before them
    this._last = {style: undefined, isDate: undefined, id: undefined};
  }

  // makes room for so many
  start(nRows, nCells) {
    this._r = 0;
    this._i = 0;
    this._rows = new Uint32Array(nRows);
    this._ends = new Uint32Array(nRows);
    this._spans = new Uint32Array(nRows * 2);
    this._attributes = [];
    this._cols = new Uint32Array(nCells);
    this._types = new Uint8Array(nCells);
    this._values = new Float64Array(nCells);
    this._styles = new Uint32Array(nCells);
    this._special = []; // models, or the XML of them for a stream
    this._strings = [];
    this._formulas = new Map(); // position of the cell => text, or null if it is in `special` now
    this._length = 0; // of the texts, only for a stream
  }

  get isEmpty() {
    return !this._r;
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
    let k = 0;
    for (let high = r; k < high; ) {
      const middle = (k + high) >> 1;
      if (rows[middle] < row) k = middle + 1;
      else high = middle;
    }
    if (rows[k] !== row) return;
    const end = k === r ? i : ends[k];
    for (let at = k ? ends[k - 1] : 0; at < end; at++) {
      if (cols[at] === col && types[at] & FORMULA) {
        if (this.isStream && k !== r) {
          // too late for a model: ExcelJS made the XML of this row before
          this.options.formulae[address] = {address, formula: this._formulas.get(at)};
          return;
        }
        const {model} = (this.isStream ? sheetRow : this.worksheet.getRow(row)).getCell(col);
        this._cellXform.prepare(model, this.options);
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
    if (n) this._gone.push({keys: keys.subarray(0, n), ends: ends.subarray(0, n), text: texts.join('')});
  }

  _addSpecial(model, row, r, i) {
    const {sharedFormula} = model;
    if (sharedFormula && !model.formula && !this.options.formulae[sharedFormula]) {
      this._moveMaster(sharedFormula, row, r, i);
    }
    this._cellXform.prepare(model, this.options);
    return this._special.push(model) - 1;
  }

  // Most rows have none. This is not in `add`, because the engines of JavaScript make good code only of what is
  // not too long: with these few lines there, a big export took 15% longer
  _addAttributes(row, r, styleId) {
    const extras = this._keep && this._keep.rows.get(row._number);
    if (!(row.height || row._hidden || styleId || row._outlineLevel || row._isCollapsed || extras)) return;
    this._attributes.push({
      row: r,
      before:
        (row.height ? `${attribute('ht', row.height)} customHeight="1"` : '') +
        (row._hidden ? ' hidden="1"' : ''),
      middle: styleId ? ` s="${styleId}" customFormat="1"` : '',
      after:
        (row._outlineLevel ? attribute('outlineLevel', row._outlineLevel) : '') +
        (row._isCollapsed ? ' collapsed="1"' : '') +
        Object.keys(extras || {}).map(name => attribute(name, extras[name])).join(''),
    });
  }

  add(row) {
    const slots = row._slots;
    const n = slots.length;
    let min = 0;
    while (min < n && slots[min] === undefined) min++;
    if (min === n && !row._isKept) return;

    const {_styleIds: styleIds, _letters: letters, _last: last, _formulas: formulas} = this;
    const {_cols: cols, _types: types, _values: values, _styles: styles, _strings: strings} = this;
    const {sharedStrings, date1904, merges, sheetNames, written} = this.options;
    const r = this._r;
    let i = this._i;
    const special = this._special.length;
    const string = strings.length;
    this._firstSpecial = special;

    const number = row._number;
    this._rows[r] = number;
    const styleId = styleIds.addStyleModel(row.style);
    this._addAttributes(row, r, styleId);

    let max = 0;
    for (let c = min; c < n; c++) {
      let value = slots[c];
      if (value === undefined) continue;
      max = c + 1;

      let cell;
      let style;
      // most values are not objects, and `instanceof` takes longer than this
      if (typeof value === 'object' && value instanceof Cell) {
        const isXml = isSpecial(value);
        cell = value;
        value = cell._raw;
        if (isXml) {
          const {type} = cell;
          if (type === ValueType.Merge && !cell._comment && !cell._val.model.covered) {
            const letter = letters[c] || (letters[c] = colCache.n2l(c + 1));
            if (sharedStrings) sharedStrings.specialDone();
            merges.add({address: letter + number, master: cell._val.model.master});
            cols[i] = c + 1;
            types[i] = EMPTY;
            styles[i++] = styleIds.addStyleModel(cell.style, type);
            continue;
          }
          const {model} = cell;
          if (this._keep) model.extras = this._keep.cells.get(model.address);
          values[i] = this._addSpecial(model, row, r, i);
          if (sharedStrings) sharedStrings.specialDone();
          cols[i] = c + 1;
          types[i++] = XML;
          continue;
        }
        style = cell._style;
      } else {
        style = row._styles[c];
      }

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
          values[i] = this._addSpecial((cell || row.getCell(c + 1)).model, row, r, i);
          cols[i] = c + 1;
          types[i++] = XML;
          continue;
        }
        const text = found ? found.text : value.formula;
        if (written && !written.hasNames) written.add(text);
        formulas.set(i, text);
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
          if (value !== null) amount = utils.dateToExcel(value, date1904);
      }

      if (!Number.isFinite(amount)) {
        // CellXform knows what to write
        values[i] = this._addSpecial((cell || row.getCell(c + 1)).model, row, r, i);
        cols[i] = c + 1;
        types[i++] = XML;
        continue;
      }

      const isDate = valueType === ValueType.Date;
      let id;
      if (style === last.style && isDate === last.isDate) {
        ({id} = last);
      } else if (style instanceof Cell.SharedStyle) {
        id = styleIds.addShared(style, valueType);
        last.style = style;
        last.isDate = isDate;
        last.id = id;
      } else {
        id = styleIds.addStyleModel(style, valueType);
      }
      if (type === EMPTY && !id) continue;

      cols[i] = c + 1;
      types[i] = type;
      styles[i] = id;
      if (type === SHARED) values[i] = sharedStrings.addText(value);
      else if ((type & ~FORMULA) === RESULT) values[i] = strings.push(value) - 1;
      else if (value !== null) values[i] = amount;
      i++;
    }

    if (this.isStream) this._finishRow(i, special, string);
    this._ends[r] = i;
    if (max) {
      this._spans[r * 2] = min + 1;
      this._spans[r * 2 + 1] = max;
    }
    this._i = i;
    this._r++;
  }

  // from now on nothing changes the XML of this row
  _finishRow(end, special, string) {
    const {_special: list, _strings: strings, _formulas: formulas, _types: types} = this;
    for (let k = special; k < list.length; k++) {
      list[k] = render(this._cellXform, list[k]);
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
    const {_attributes: attributes, _formulas: formulas, _r: r, _i: i} = this;
    if (attributes.length && attributes[attributes.length - 1].row === r) attributes.pop();
    [...formulas.keys()].forEach(at => at >= i && formulas.delete(at));
    this._special.length = this._firstSpecial;
  }

  take() {
    const {_r: r, _i: i} = this;
    if (this.isStream && this._formulas.size) this._keepFormulas();
    return {
      rows: this._rows.subarray(0, r),
      ends: this._ends.subarray(0, r),
      spans: this._spans.subarray(0, r * 2),
      attributes: this._attributes,
      cols: this._cols.subarray(0, i),
      types: this._types.subarray(0, i),
      values: this._values.subarray(0, i),
      styles: this._styles.subarray(0, i),
      // the master of a shared formula knows its range only when all the cells are prepared
      xml: this.isStream ? this._special : this._special.map(model => render(this._cellXform, model)),
      strings: this._strings,
      formulas: [...this._formulas.values()].filter(formula => formula !== null),
    };
  }
}

const packSheet = (worksheet, options, styleIds) => {
  let nRows = 0;
  let nCells = 0;
  worksheet._rows.forEach(row => {
    if (row && (row._slots.length || row._isKept)) {
      nRows++;
      nCells += row._slots.length;
    }
  });
  const packer = new SheetPacker(worksheet, options, styleIds, false);
  packer.start(nRows, nCells);
  worksheet._rows.forEach(row => {
    if (row) packer.add(row);
  });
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
  constructor() {
    super();
    this.map.sheetData = {
      prepare(rows, options) {
        if (!options.styleIds) options.styleIds = new StyleIds(options.styles);
        rows.sheet = packSheet(rows.worksheet, options, options.styleIds);
      },
      render(xmlStream) {
        xmlStream.writeXml(SHEET_DATA);
      },
    };
  }
}

// data as a Buffer without a copy, or null if it is not bytes
const toBytes = data => {
  if (Buffer.isBuffer(data)) return data;
  if (data instanceof Uint8Array) return Buffer.from(data.buffer, data.byteOffset, data.length);
  if (data instanceof ArrayBuffer) return Buffer.from(data);
  return null;
};

// Same interface as ZipWriter, but the engine makes the file
class FastZipWriter extends ZipStream.ZipWriter {
  constructor(engine, level) {
    super();
    this.engine = engine;
    this.level = level;
    this.parts = [];
    this.index = new Map();
  }

  // as in JSZip, the last file with a name takes the place of the first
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
    const isEmpty = !sheet.rows.length;
    const head = xml.slice(0, at) + (isEmpty ? SHEET_DATA : '<sheetData>');
    const tail = (isEmpty ? '' : '</sheetData>') + xml.slice(at + SHEET_DATA.length);
    this._add(name, {head, tail, sheet});
  }

  appendStrings(strings, {name}) {
    this._add(name, {strings});
  }

  generate() {
    return this.engine.write(this.parts, this.level);
  }

  async finalize() {
    try {
      const content = await this.generate();
      this.stream.end(content);
      this.emit('finish');
    } catch (error) {
      this.emit('error', error);
    }
  }
}

// the compression level for the `zip` option, or undefined if only JSZip knows what to do
const levelOf = zip => {
  const {compression, compressionOptions, ...others} = zip || {};
  if (Object.keys(others).length) return undefined;
  if (compression === 'STORE') return 0;
  if (compression && compression !== 'DEFLATE') return undefined;
  const {level} = compressionOptions || {};
  if (!level) return 6; // JSZip does the same for 0
  return Number.isInteger(level) && level >= 1 && level <= 9 ? level : undefined;
};

module.exports = {StringTable, StyleIds, SheetPacker, countSpecial, FastWorksheetXform, FastZipWriter, levelOf, dimensionsOf, toBytes};
