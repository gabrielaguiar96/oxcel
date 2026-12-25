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
const {EMPTY, NUMBER, SHARED, BOOLEAN, XML, Refusal} = require('../engine/types');
const WorksheetXform = require('./xform/sheet/worksheet-xform');
const CellXform = require('./xform/sheet/cell-xform');
const SharedStringXform = require('./xform/strings/shared-string-xform');

const {ValueType} = Enums;

// Same job as SharedStringsXform when writing
class StringTable {
  constructor() {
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
      this._index.set(text, index);
      this.list.push(text);
    }
    return index;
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

// StylesXform.addStyleModel builds the XML of the style to find out if it is new. This asks it
// only once for each different style.
class StyleIds {
  constructor(styles) {
    this.styles = styles;
    this.shared = [new Map(), new Map()];
    this.json = new Map();
  }

  // the type of the value matters only for dates: they get a default format
  static key(style, type) {
    return (type === ValueType.Date ? 'd' : 'n') + JSON.stringify(style);
  }

  // for a style object that many cells may share
  addShared(style, type) {
    const map = this.shared[type === ValueType.Date ? 1 : 0];
    let id = map.get(style);
    if (id === undefined) {
      id = this._add(Object.assign({}, style), type);
      map.set(style, id);
    }
    return id;
  }

  // for the style object of one cell
  addStyleModel(style, type) {
    const {weakMap} = this.styles;
    if (!style || !weakMap) return this.styles.addStyleModel(style, type);
    let id = weakMap.get(style);
    if (id === undefined) {
      id = this._add(style, type);
      weakMap.set(style, id);
    }
    return id;
  }

  _add(style, type) {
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
  const letters = [];
  let r = 0;
  let i = 0;

  worksheet._rows.forEach(row => {
    if (!row) return;
    const slots = row._slots;
    const n = slots.length;
    let min = 0;
    while (min < n && slots[min] === undefined) min++;
    if (min === n && !row.height) return;

    const number = row._number;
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
      if (value instanceof Cell) {
        cell = value;
        value = cell._raw;
        if (cell._val !== undefined || cell._comment) {
          const {type} = cell;
          if (type === ValueType.Merge && !cell._comment) {
            const letter = letters[c] || (letters[c] = colCache.n2l(c + 1));
            merges.add({address: letter + number, master: cell._val.model.master});
            cols[i] = c + 1;
            types[i] = EMPTY;
            styles[i++] = styleIds.addStyleModel(cell.style, type);
            continue;
          }
          const {model} = cell;
          cellXform.prepare(model, cellOptions);
          cols[i] = c + 1;
          types[i] = XML;
          values[i++] = special.push(model) - 1;
          continue;
        }
        style = cell._style;
      } else {
        style = row._styles[c];
      }

      let type;
      let valueType;
      switch (typeof value) {
        case 'string':
          type = SHARED;
          valueType = ValueType.String;
          break;
        case 'number':
          type = NUMBER;
          valueType = ValueType.Number;
          break;
        case 'boolean':
          type = BOOLEAN;
          valueType = ValueType.Boolean;
          break;
        default:
          type = value === null ? EMPTY : NUMBER;
          valueType = value === null ? ValueType.Null : ValueType.Date;
      }

      const id =
        cell && !cell._shared
          ? styleIds.addStyleModel(style, valueType)
          : styleIds.addShared(style || Cell.EMPTY_STYLE, valueType);
      if (value === null && !id) continue;

      cols[i] = c + 1;
      types[i] = type;
      styles[i] = id;
      if (type === SHARED) values[i] = sharedStrings.addText(value);
      else if (valueType === ValueType.Date) values[i] = utils.dateToExcel(value, date1904);
      else if (type !== EMPTY) values[i] = +value;
      i++;
    }

    rows[r] = number;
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

const toBuffer = data => {
  if (Buffer.isBuffer(data)) return data;
  if (data instanceof Uint8Array) return Buffer.from(data.buffer, data.byteOffset, data.length);
  if (data instanceof ArrayBuffer) return Buffer.from(data);
  throw new Refusal('unknown type of media');
};

// Same interface as ZipWriter, but the engine makes the file
class FastZipWriter extends ZipStream.ZipWriter {
  constructor(engine, level) {
    super();
    this.engine = engine;
    this.level = level;
    this.parts = [];
  }

  append(data, {name, base64}) {
    if (base64) data = Buffer.from(data, 'base64');
    else if (typeof data !== 'string') data = toBuffer(data);
    this.parts.push({name, data});
  }

  appendSheet(xml, {sheet}, {name}) {
    const at = xml.indexOf(SHEET_DATA);
    const head = xml.slice(0, at);
    const tail = xml.slice(at + SHEET_DATA.length);
    this.parts.push({name, data: {head, tail, sheet}});
  }

  appendStrings(strings, {name}) {
    this.parts.push({name, data: {strings}});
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

module.exports = {StringTable, FastWorksheetXform, FastZipWriter, levelOf, dimensionsOf};
