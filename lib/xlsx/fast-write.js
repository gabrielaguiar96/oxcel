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
      index = this.list.length;
      this._richIndex.set(xml, index);
      this.list.push(null);
      this.rich.set(index, xml);
    }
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
    if (style && !isPlain(style, 5)) return this.styles.addStyleModel(style, type);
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

const packSheet = (worksheet, options, styleIds) => {
  const {sharedStrings, date1904, merges} = options;
  const cellXform = new CellXform();
  const cellOptions = Object.assign({}, options, {styles: styleIds});

  let nRows = 0;
  let nCells = 0;
  worksheet._rows.forEach(row => {
    if (row && (row.height || row._slots.length)) {
      nRows++;
      nCells += row._slots.length;
    }
  });

  const rows = new Uint32Array(nRows);
  const ends = new Uint32Array(nRows);
  const spans = new Uint32Array(nRows * 2);
  const attributes = [];
  const cols = new Uint32Array(nCells);
  const types = new Uint8Array(nCells);
  const values = new Float64Array(nCells);
  const styles = new Uint32Array(nCells);
  const special = [];
  const strings = [];
  const formulas = new Map(); // position of the cell => text, or null if it is in `special` now
  const letters = [];
  // most cells have the style of the one before them
  let lastStyle;
  let lastIsDate;
  let lastId;
  let r = 0;
  let i = 0;

  // The master of a shared formula must be a model too, and ExcelJS wants it before its clones.
  // It was a plain formula until now
  const moveMaster = address => {
    const {row, col} = colCache.decodeAddress(address);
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
        const {model} = worksheet.getCell(address);
        cellXform.prepare(model, cellOptions);
        types[at] = XML;
        values[at] = special.push(model) - 1;
        formulas.set(at, null);
        return;
      }
    }
  };

  const addSpecial = model => {
    const {sharedFormula} = model;
    if (sharedFormula && !model.formula && !cellOptions.formulae[sharedFormula]) {
      moveMaster(sharedFormula);
    }
    cellXform.prepare(model, cellOptions);
    return special.push(model) - 1;
  };

  worksheet._rows.forEach(row => {
    if (!row) return;
    const slots = row._slots;
    const n = slots.length;
    let min = 0;
    while (min < n && slots[min] === undefined) min++;
    if (min === n && !row.height) return;

    const number = row._number;
    rows[r] = number;
    const styleId = styleIds.addStyleModel(row.style);
    if (row.height || row._hidden || styleId || row._outlineLevel) {
      attributes.push({
        row: r,
        before:
          (row.height ? `${attribute('ht', row.height)} customHeight="1"` : '') +
          (row._hidden ? ' hidden="1"' : ''),
        middle: styleId ? ` s="${styleId}" customFormat="1"` : '',
        after:
          (row._outlineLevel ? attribute('outlineLevel', row._outlineLevel) : '') +
          (row.collapsed ? ' collapsed="1"' : ''),
      });
    }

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
          if (type === ValueType.Merge && !cell._comment) {
            const letter = letters[c] || (letters[c] = colCache.n2l(c + 1));
            sharedStrings.specialDone();
            merges.add({address: letter + number, master: cell._val.model.master});
            cols[i] = c + 1;
            types[i] = EMPTY;
            styles[i++] = styleIds.addStyleModel(cell.style, type);
            continue;
          }
          values[i] = addSpecial(cell.model);
          sharedStrings.specialDone();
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
        const {result} = value;
        if (result === null || result === undefined) {
          type = FORMULA;
        } else if (typeof result === 'string') {
          type = FORMULA + RESULT;
        } else if (typeof result === 'number' || result instanceof Date) {
          type = FORMULA + NUMBER;
        } else if (typeof result === 'boolean') {
          type = FORMULA + BOOLEAN;
        } else {
          values[i] = addSpecial((cell || worksheet.getCell(number, c + 1)).model);
          cols[i] = c + 1;
          types[i++] = XML;
          continue;
        }
        formulas.set(i, value.formula);
        value = result === undefined ? null : result;
      }

      let valueType;
      switch (typeof value) {
        case 'string':
          type = type || SHARED;
          valueType = ValueType.String;
          break;
        case 'number':
          type = type || NUMBER;
          valueType = ValueType.Number;
          break;
        case 'boolean':
          type = type || BOOLEAN;
          valueType = ValueType.Boolean;
          break;
        default:
          type = type || (value === null ? EMPTY : NUMBER);
          valueType = value === null ? ValueType.Null : ValueType.Date;
      }

      const isDate = valueType === ValueType.Date;
      let id;
      if (style === lastStyle && isDate === lastIsDate) {
        id = lastId;
      } else if (style instanceof Cell.SharedStyle) {
        id = styleIds.addShared(style, valueType);
        lastStyle = style;
        lastIsDate = isDate;
        lastId = id;
      } else {
        id = styleIds.addStyleModel(style, valueType);
      }
      if (type === EMPTY && !id) continue;

      cols[i] = c + 1;
      types[i] = type;
      styles[i] = id;
      if (type === SHARED) values[i] = sharedStrings.addText(value);
      else if (type === FORMULA + RESULT) values[i] = strings.push(value) - 1;
      else if (isDate) values[i] = utils.dateToExcel(value, date1904);
      else if (value !== null) values[i] = +value;
      i++;
    }

    ends[r] = i;
    if (max) {
      spans[r * 2] = min + 1;
      spans[r * 2 + 1] = max;
    }
    r++;
  });

  // the master of a shared formula knows its range only when all the cells are prepared
  const xml = special.map(model => {
    const xmlStream = new XmlStream();
    cellXform.render(xmlStream, model);
    return xmlStream.xml;
  });

  return {
    rows: rows.subarray(0, r),
    ends: ends.subarray(0, r),
    spans: spans.subarray(0, r * 2),
    attributes,
    cols: cols.subarray(0, i),
    types: types.subarray(0, i),
    values: values.subarray(0, i),
    styles: styles.subarray(0, i),
    xml,
    strings,
    formulas: [...formulas.values()].filter(formula => formula !== null),
  };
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
    const head = xml.slice(0, at);
    const tail = xml.slice(at + SHEET_DATA.length);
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

module.exports = {StringTable, countSpecial, FastWorksheetXform, FastZipWriter, levelOf, dimensionsOf, toBytes};
