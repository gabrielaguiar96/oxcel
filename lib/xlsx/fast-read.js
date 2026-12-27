// From the packed columns that an engine reads to the rows of a worksheet.
// Rows are made when somebody needs them. Plain values go to the row as they are. Every other
// cell goes through the CellXform of ExcelJS.
const {SaxesParser} = require('saxes');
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
const CellXform = require('./xform/sheet/cell-xform');
const SharedStringXform = require('./xform/strings/shared-string-xform');
const SharedStringsXform = require('./xform/strings/shared-strings-xform');
const {hasCodes, plainNames} = require('./keep/xml');

const {ValueType} = Enums;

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

// BaseXform.parseStream for texts that are all here, without waiting. Each text is one element
class XmlReader {
  constructor() {
    this.depth = 0;
    this.done = false;
    this.parser = new SaxesParser();
    this.parser.on('error', error => {
      throw error;
    });
    this.parser.on('opentag', node => {
      this.depth++;
      if (this.xform) this.xform.parseOpen(node);
    });
    const onText = value => {
      if (this.xform && !this.done) this.xform.parseText(value);
    };
    this.parser.on('text', onText);
    this.parser.on('cdata', onText);
    this.parser.on('closetag', node => {
      this.depth--;
      // at an element that it does not know, ExcelJS leaves the rest of the file
      if (this.done) throw new Error('the element ends too early');
      this.done = !this.xform.parseClose(node.name);
    });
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
  read(text, xform) {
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
    new XmlReader().read(plainNames(head + tail), new SharedStringsXform());
    this.strings = strings;
    this.special = new Map();
    this.cache = new Array(strings.length).fill(undefined);
    let isCoded = false;
    const others = xml.filter(({index, text}) => {
      const [, plain] = PLAIN_TEXT.exec(text) || [];
      if (plain === undefined) return true;
      const value = utils.decodeCodes(plain);
      this.special.set(index, value);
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
  ['s', 'ht', 'hidden', 'outlineLevel', 'collapsed'].map(name => [
    name,
    {usual: ` ${name}="`, any: new RegExp(`(?:^|\\s)${name}\\s*=\\s*["']([^"']*)`)},
  ])
);
const UNUSUAL_TAG = /^[^ ]|'|=[^"]| =|[\t\n\r]/;

const attributeOf = (tag, {usual, any}, isUsual) => {
  if (!isUsual) return (any.exec(tag) || [])[1];
  const at = tag.indexOf(usual);
  return at < 0 ? undefined : tag.slice(at + usual.length, tag.indexOf('"', at + usual.length));
};

// The rows of a sheet that nobody asked for yet
class LazyRows {
  // `options` is what WorksheetXform.reconcile gives to the xforms of the rows
  constructor(sheet, options) {
    this.sheet = sheet;
    this.cellXform = new CellXform();
    // the result of a formula that is a text without characters. In an .xls it is this text
    this.emptyText = CellXform.keepsEmptyResults ? '' : Cell.EMPTY_TEXT;
    this.options = {
      styles: {getStyleModel: id => this.styleOf(id).snapshot},
      sharedStrings: options.sharedStrings,
      date1904: options.date1904,
      hyperlinkMap: options.hyperlinkMap,
      tooltips: options.tooltips,
      linkRanges: options.linkRanges,
      commentsMap: options.commentsMap,
      dynamicArrays: options.dynamicArrays,
    };
    this.styles = options.styles;
    this.styleCache = [];
    this.rowStyles = new Map();

    const {rows, cols, types, values, styles, count, shares, attributes, xml} = sheet;
    this.xml = new XmlReader().readAll(xml, () => new CellXform());
    this.shares = new Map(shares.map(share => [share.at, share]));
    this.attributes = new Map();
    attributes.forEach(({row, text}) => {
      const isUsual = !UNUSUAL_TAG.test(text);
      const get = name => attributeOf(text, name, isUsual);
      const styleId = parseInt(get(ROW.s), 10) || 0;
      const {style} = this.styleOf(styleId);
      this.attributes.set(row, {
        height: parseFloat(get(ROW.ht)),
        hidden: utils.parseBoolean(get(ROW.hidden)),
        outlineLevel: parseInt(get(ROW.outlineLevel), 10) || 0,
        collapsed: utils.parseBoolean(get(ROW.collapsed)),
        style: style && this.rowStyleOf(style),
        named: style && style[Cell.NAMED],
      });
    });

    // rows with a link or a comment: each of their cells needs a look at the maps
    this.special = new Set();
    [options.hyperlinkMap, options.commentsMap].forEach(map =>
      Object.keys(map || {}).forEach(address => {
        const digits = /\d+$/.exec(address);
        if (digits) this.special.add(+digits[0]);
      })
    );

    // number => position. The last one wins, as in ExcelJS
    this.index = new Map();
    this.lastRow = 0;
    for (let k = 0; k < rows.length; k++) {
      this.index.set(rows[k], k);
      if (rows[k] > this.lastRow) this.lastRow = rows[k];
    }

    this.lastCol = 0;
    const nStrings = options.sharedStrings ? options.sharedStrings.length : 0;
    const checkString = index => {
      if (!(index >= 0 && index < nStrings)) throw new Refusal('no such shared string');
    };
    this.xml.forEach(({type, value, ssId}) => {
      if (type === ValueType.String && typeof value === 'number') checkString(value);
      if (ssId !== undefined) checkString(ssId);
    });
    let k = 0;
    this.firstFormula = new Uint32Array(rows.length);
    // The master of each clone of a shared formula. ExcelJS finds it only if it comes first, and
    // it may be in a row that is not made yet, so find them all now
    this.masters = new Map(); // position of the clone => address
    const masters = {};
    let nFormulas = 0;
    for (let i = 0; i < count; i++) {
      const type = types[i];
      while (i >= sheet.ends[k]) this.firstFormula[++k] = nFormulas;
      if (type === XML && !this.xml[values[i]].address) {
        this.xml[values[i]].address = colCache.n2l(cols[i]) + rows[k];
      }
      const formula = type === XML ? this.xml[values[i]] : type & FORMULA && this.shares.get(nFormulas);
      if (formula && (formula.shareType || (type !== XML && formula.type)) === 'shared') {
        if (formula.ref) masters[formula.si] = colCache.n2l(cols[i]) + rows[k];
        else {
          const master = masters[formula.si];
          this.masters.set(i, master);
          if (!master && options.damage) {
            // the text may be in the cell too
            if (!(type === XML ? formula.formula : sheet.formulas.get(nFormulas))) {
              options.damage.loseFormulas('formulas.shared', options.sheetName);
            }
          }
        }
      }
      if (type & FORMULA) nFormulas++;
      // the user may change a style after the first rows are made, so look at all of them now
      if (styles[i]) this.styleOf(styles[i]);
      if (type === SHARED) checkString(values[i]);
      if (cols[i] > this.lastCol) {
        const isEmpty =
          type === XML ? this.xml[values[i]].type === ValueType.Merge : type === EMPTY && !styles[i];
        const exists =
          !isEmpty ||
          (this.isSpecial(rows[k]) && linkOf(options, colCache.n2l(cols[i]) + rows[k], ValueType.Null));
        if (exists) this.lastCol = cols[i];
      }
    }
    while (++k < rows.length) this.firstFormula[k] = nFormulas;
  }

  styleOf(id) {
    let entry = this.styleCache[id];
    if (!entry) {
      const style = (id && this.styles && this.styles.getStyleModel(id)) || undefined;
      const isDate = !!style && utils.isDateFmt(style.numFmt);
      entry = {
        style,
        isDate,
        dateStyle: isDate ? new Cell.DateStyle(style) : undefined,
        // for CellXform.reconcile, that only looks at the format
        snapshot: style && {numFmt: style.numFmt},
      };
      this.styleCache[id] = entry;
    }
    return entry;
  }

  // a row gets a copy of its style
  rowStyleOf(style) {
    let json = this.rowStyles.get(style);
    if (!json) this.rowStyles.set(style, (json = JSON.stringify(style)));
    return json;
  }

  // the finished model of a cell
  reconciled(i, address, formula) {
    const model = this.modelOf(i, address, formula);
    const {style} = this.styleOf(model.styleId || 0);
    this.options.formulae = {[model.si]: this.masters.get(i)};
    this.cellXform.reconcile(model, this.options);
    if (style) model.style = style;
    return model;
  }

  // the model that CellXform.parse gives for a cell
  modelOf(i, address, formula) {
    const {types, values, styles, strings, formulas} = this.sheet;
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
      const share = this.shares.get(formula) || {};
      model.type = ValueType.Formula;
      model.si = share.si;
      model.shareType = share.type;
      model.ref = share.ref;
      model.formula = formulas.get(formula) || undefined;
      if (value === '' && this.emptyText) model[this.emptyText] = true;
      else if (value !== undefined) model.result = value;
    } else if (value !== undefined) {
      model.value = value;
    }
    return model;
  }

  isSpecial(number) {
    const {linkRanges} = this.options;
    return this.special.has(number) || (!!linkRanges && linkRanges.hasRow(number));
  }

  has(number) {
    return this.index.has(number);
  }

  // Puts the texts, numbers and dates of cells from `i` on in a row that has room for them. Gives the place of the
  // first cell that is something else, or `end`. Most cells are like these, and a small function is faster
  _fillRow(row, i, end) {
    const {cols, types, values, styles} = this.sheet;
    const {sharedStrings} = this.options;
    const date1904 = !!this.options.date1904;
    const {_slots: slots, _styles: slotStyles} = row;
    const {styleCache} = this;
    for (; i < end; i++) {
      const type = types[i];
      const index = cols[i] - 1;
      // the columns may go down
      if (index >= slots.length) return i;
      // the constructor has made all of them, but for 0
      const entry = styles[i] ? styleCache[styles[i]] : this.styleOf(0);
      let value;
      if (type === NUMBER) {
        value = values[i];
        if (entry.isDate) {
          row._date1904 = date1904;
          slots[index] = value;
          slotStyles[index] = entry.dateStyle;
          continue;
        }
      } else if (type === SHARED && sharedStrings) {
        value = sharedStrings.getString(values[i]);
        if (typeof value !== 'string') return i;
      } else {
        return i;
      }
      slots[index] = value;
      slotStyles[index] = entry.style || Cell.EMPTY_STYLE;
    }
    return end;
  }

  // Row.model = the model that RowXform gives, without the model
  makeRow(worksheet, number) {
    const k = this.index.get(number);
    const {ends, cols, types, values, styles} = this.sheet;
    const {sharedStrings} = this.options;
    const row = new Row(worksheet, number);
    const special = this.isSpecial(number);
    const {strings, formulas} = this.sheet;
    let formula = this.firstFormula[k];

    const first = k ? ends[k - 1] : 0;
    // almost always the last cell is in the last column
    const last = cols[ends[k] - 1];
    if (ends[k] > first) row._reserve(last, last === ends[k] - first);
    for (let i = special ? first : this._fillRow(row, first, ends[k]); i < ends[k]; i++) {
      const type = types[i];
      const col = cols[i];
      if (type & FORMULA && !special && !this.shares.has(formula) && type !== FORMULA + ERROR) {
        const {style, isDate} = this.styleOf(styles[i]);
        const kind = type - FORMULA;
        // ExcelJS makes a date of any result
        const text = kind === RESULT ? strings.get(values[i]) || this.emptyText : undefined;
        if (!isDate || kind === NUMBER || kind === EMPTY || text === Cell.EMPTY_TEXT) {
          let result = text;
          if (kind === NUMBER) {
            result = isDate ? utils.excelToDate(values[i], this.options.date1904) : values[i];
          } else if (kind === BOOLEAN) {
            result = values[i] !== 0;
          }
          const value = new Cell.PlainFormula(formulas.get(formula++), result);
          row._setPlain(col, value, style || Cell.EMPTY_STYLE);
          continue;
        }
      }
      if (type >= XML || special || (type === SHARED && !sharedStrings)) {
        const address = colCache.n2l(col) + number;
        const model = this.reconciled(i, address, formula);
        if (type & FORMULA) formula++;
        if (model.type !== ValueType.Merge) {
          row.getCellEx({address, row: number, col}).model = model;
        }
      } else if (type !== EMPTY || styles[i]) {
        const {style, isDate, dateStyle} = this.styleOf(styles[i]);
        let value = null;
        if (type === SHARED) {
          value = sharedStrings.getString(values[i]);
        } else if (type === NUMBER) {
          value = values[i];
          if (isDate) {
            row._setSerial(col, value, dateStyle, !!this.options.date1904);
            continue;
          }
        } else if (type === BOOLEAN) {
          value = values[i] !== 0;
        }
        if (type === SHARED && typeof value === 'object' && value !== null) {
          const model = this.reconciled(i, colCache.n2l(col) + number);
          row.getCellEx({address: model.address, row: number, col}).model = model;
        } else {
          row._setPlain(col, value, style || Cell.EMPTY_STYLE);
        }
      } else if (row._slots[col - 1] === undefined) {
        row._setPlain(col, undefined, undefined);
      }
    }

    row._trim();

    const attributes = this.attributes.get(k);
    if (attributes) {
      if (attributes.height) row.height = attributes.height;
      if (attributes.hidden) row.hidden = true;
      row._setOutline(attributes.outlineLevel, attributes.collapsed);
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
const rename = (bytes, {names, contents}) => {
  const zip = require('../engine/zip');
  return zip.build(
    zip.list(bytes).map(entry => {
      const name = names.get(entry.name) || entry.name;
      const data = contents.get(name);
      if (!data) return {...entry, name, data: [entry.data]};
      return {name, method: 0, crc: zip.crc32(data), size: data.length, data: [data]};
    })
  );
};

module.exports = {ReadStrings, FastReadWorksheetXform, LazyRows, unpacker, rename};
