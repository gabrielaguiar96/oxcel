// The faults of the original ExcelJS that oxcel corrects, put right in the original too. So the tests
// that compare both see all the other differences. Each one has its own test somewhere else.
const {ValueType} = require('exceljs-original/lib/doc/enums');
const colCache = require('exceljs-original/lib/utils/col-cache');
const utils = require('../../lib/utils/utils');
const {isEmptyStyle} = require('../../lib/doc/cell');
const NumFmtXform = require('../../lib/xlsx/xform/style/numfmt-xform');
const StyleXform = require('../../lib/xlsx/xform/style/style-xform');

const isNoNumber = value =>
  (typeof value === 'number' && !Number.isFinite(value)) || (value instanceof Date && Number.isNaN(+value));

// Changes a method: `change(old)` gives the new one
const replace = (object, name, change) => {
  object[name] = change(object[name]);
};

// `load` gives a module of the original by its path in lib
const correct = load => {
  // NaN, infinity and dates that are none
  const {prototype: cell} = load('xlsx/xform/sheet/cell-xform');
  replace(cell, 'render', render => function(xmlStream, model) {
    if (isNoNumber(model.value)) model = {...model, type: ValueType.Error, value: {error: '#NUM!'}};
    if (isNoNumber(model.result)) model = {...model, result: undefined};
    return render.call(this, xmlStream, model);
  });
  // the result of a formula with a date format is a date only if it is a number
  replace(cell, 'reconcile', reconcile => function(model, options) {
    const {type, result} = model;
    reconcile.call(this, model, options);
    if (type === ValueType.Formula && result !== undefined && typeof result !== 'number') {
      model[model.type === ValueType.Hyperlink ? 'text' : 'result'] = result;
    }
  });

  // the spaces around a formula and around the text of a cell, and what looks like _x0041_ there
  replace(load('utils/xml-stream').prototype, 'leafNode', leafNode => function(name, attributes, text) {
    if (typeof text !== 'string' || (name !== 'v' && name !== 'f')) return leafNode.call(this, name, attributes, text);
    const all = utils.isSpaced(text) ? {...attributes, 'xml:space': 'preserve'} : attributes;
    return leafNode.call(this, name, all, text.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_'));
  });

  const charOf = (_all, code) => String.fromCharCode(parseInt(code, 16));
  const decoded = text => (typeof text === 'string' ? text.replace(/_x([0-9A-Fa-f]{4})_/g, charOf) : text);
  replace(cell, 'parseClose', parseClose => function(name) {
    const {model, t, parser} = this;
    if (name === 'c' && !parser && model) {
      if (model.formula) model.formula = decoded(model.formula);
      if (t === 'str' || t === 'inlineStr') model.value = decoded(model.value);
    }
    return parseClose.call(this, name);
  });

  // _x0041_ in a text, and _x000d_ with small letters
  const {prototype: textXform} = load('xlsx/xform/strings/text-xform');
  Object.defineProperty(textXform, 'model', {
    configurable: true,
    get() {
      return decoded(this._text.join(''));
    },
  });
  replace(textXform, 'render', render => function(xmlStream, model) {
    return render.call(this, xmlStream, `${model}`.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_'));
  });

  // rows without a number and cells without an address
  const {prototype: row} = load('xlsx/xform/sheet/row-xform');
  replace(row, 'parseOpen', parseOpen => function(node) {
    const {attributes} = node;
    if (!this.parser && node.name === 'row') {
      this.lastNumber = attributes.r ? parseInt(attributes.r, 10) : (this.lastNumber || 0) + 1;
      this.lastCol = 0;
      node = {...node, attributes: {...attributes, r: this.lastNumber}};
    } else if (!this.parser && node.name === 'c') {
      const r = attributes.r || colCache.encodeAddress(this.lastNumber, this.lastCol + 1);
      const letters = /^[A-Z]+/.exec(r);
      this.lastCol = letters ? colCache.l2n(letters[0]) : 0;
      node = {...node, attributes: {...attributes, r}};
    }
    return parseOpen.call(this, node);
  });

  // elements in a cell that are not in the models, such as phonetic text
  const KNOWN = ['c', 'f', 'v', 'is', 't', 'r'];
  replace(cell, 'parseOpen', parseOpen => function(node) {
    if (this.depth || (!this.parser && !KNOWN.includes(node.name))) {
      this.depth = (this.depth || 0) + 1;
      return true;
    }
    if (node.name === 'r' && !this.parser && typeof this.model.value === 'string') {
      this.model.value = {richText: [{text: this.model.value}]};
    }
    return parseOpen.call(this, node);
  });
  replace(cell, 'parseText', parseText => function(text) {
    if (!this.depth) parseText.call(this, text);
  });
  replace(cell, 'parseClose', parseClose => function(name) {
    if (!this.depth) return parseClose.call(this, name);
    this.depth--;
    return true;
  });
  const {prototype: string} = load('xlsx/xform/strings/shared-string-xform');
  replace(string, 'parseOpen', parseOpen => function(node) {
    if (node.name === 'r' && !this.parser && typeof this.model === 'string') {
      this.model = {richText: this.model ? [{text: this.model}] : []};
    }
    return parseOpen.call(this, node);
  });

  // a file without styles, or with some parts of them
  const Styles = load('xlsx/xform/style/styles-xform');
  replace(load('xlsx/xlsx').prototype, 'reconcile', reconcile => function(model, options) {
    if (!model.styles || !model.styles.model) {
      model.styles = new Styles();
      model.styles.model = {};
    }
    const {styles} = model;
    styles.model = {styles: [], fonts: [], borders: [], fills: [], dxfs: [], ...styles.model};
    styles.index = styles.index || {model: [], numFmt: []};
    return reconcile.call(this, model, options);
  });

  // a new font for one of the cells with a style of the file, and the sides of a border without a line
  const ofFile = new WeakSet();
  replace(Styles.prototype, 'getStyleModel', getStyleModel => function(id) {
    const style = getStyleModel.call(this, id);
    if (style) ofFile.add(style);
    const {border = {}} = style || {};
    Object.keys(border).forEach(side => {
      if ((border[side].style || 'none') === 'none') delete border[side];
    });
    return style;
  });
  for (const name of ['cell', 'row', 'column']) {
    const {prototype} = load(`doc/${name}`);
    for (const key of ['numFmt', 'font', 'alignment', 'border', 'fill', 'protection']) {
      const property = Object.getOwnPropertyDescriptor(prototype, key);
      replace(property, 'set', set => function(value) {
        if (ofFile.has(this.style)) this.style = {...this.style};
        set.call(this, value);
      });
      Object.defineProperty(prototype, key, property);
    }
  }

  // a row with a style and without cells
  const {prototype: docRow} = load('doc/row');
  const rowModel = Object.getOwnPropertyDescriptor(docRow, 'model');
  replace(rowModel, 'get', get => function() {
    const model = get.call(this);
    if (model || isEmptyStyle(this.style)) return model;
    const {number, style, hidden, outlineLevel, collapsed} = this;
    return {cells: [], number, min: 0, max: 0, height: this.height, style, hidden, outlineLevel, collapsed};
  });
  Object.defineProperty(docRow, 'model', rowModel);
  // the range of the sheet is still the one of the cells and the heights
  const {prototype: sheet} = load('doc/worksheet');
  const Range = load('doc/range');
  const sheetModel = Object.getOwnPropertyDescriptor(sheet, 'model');
  replace(sheetModel, 'get', get => function() {
    const model = get.call(this);
    model.dimensions = new Range();
    model.rows.forEach(({number, min, max, height}) => {
      if (max || height) model.dimensions.expand(number, min, number, max);
    });
    return model;
  });
  Object.defineProperty(sheet, 'model', sheetModel);
  replace(load('stream/xlsx/worksheet-writer').prototype, '_writeRow', writeRow => function(written) {
    const isKept = !isEmptyStyle(written.style) && !written.hasValues;
    return writeRow.call(this, isKept ? Object.create(written, {hasValues: {value: true}}) : written);
  });

  // quotePrefix
  const Style = load('xlsx/xform/style/style-xform');
  Style.prototype.parseOpen = StyleXform.prototype.parseOpen;
  Style.prototype.render = StyleXform.prototype.render;
  replace(Styles.prototype, 'getStyleModel', getStyleModel => function(id) {
    const style = getStyleModel.call(this, id);
    if (style && this.model.styles[id].quotePrefix) style.quotePrefix = true;
    return style;
  });
  replace(Styles.prototype, 'addStyleModel', addStyleModel => function(model, cellType) {
    this.isQuoted = model && model.quotePrefix;
    return addStyleModel.call(this, model, cellType);
  });
  replace(Styles.prototype, '_addStyle', addStyle => function(style) {
    return addStyle.call(this, this.isQuoted ? {...style, quotePrefix: true} : style);
  });

  // number formats: what is a text, what is a date, and the ones of some languages
  // The first days of 1900 depend on the format. The original asks if it is one of dates just before it
  // makes a date, and a cell is written with its own
  let numFmt = utils.DATE_FORMAT;
  Object.assign(load('utils/utils'), {
    parseIsoDate: utils.parseIsoDate,
    isDateFmt(format) {
      numFmt = format;
      return utils.isDateFmt(format);
    },
    excelToDate: (value, date1904) => utils.toDate(value, date1904, numFmt),
    dateToExcel: (value, date1904) => utils.toNumber(value, date1904, numFmt),
  });
  replace(cell, 'render', render => function(xmlStream, model) {
    numFmt = (model.style && model.style.numFmt) || utils.DATE_FORMAT;
    render.call(this, xmlStream, model);
    numFmt = utils.DATE_FORMAT;
  });
  const Format = load('xlsx/xform/style/numfmt-xform');
  Format.getDefaultFmtCode = NumFmtXform.getDefaultFmtCode;
  Format.prototype.parseOpen = NumFmtXform.prototype.parseOpen;

  // t="d"
  replace(cell, 'parseClose', parseClose => function(name) {
    const {model, t} = this;
    const value = model && model.value;
    if (name !== 'c' || t !== 'd' || !value) return parseClose.call(this, name);
    parseClose.call(this, name);
    const date = utils.parseIsoDate(value);
    if (model.type === ValueType.Formula) {
      model.result = date;
    } else {
      model.value = date;
      model.type = {number: ValueType.Number, string: ValueType.String}[typeof date] || ValueType.Date;
    }
    return false;
  });

  // properties that are not in the models
  const {prototype: core} = load('xlsx/xform/core/core-xform');
  replace(core, 'parseOpen', parseOpen => function(node) {
    if (!this.parser && !/coreProperties$/.test(node.name) && !this.map[node.name]) {
      let depth = 0;
      this.parser = {parseOpen: () => depth++, parseText() {}, parseClose: () => --depth > 0};
    }
    return parseOpen.call(this, node);
  });
  replace(core, 'render', render => function(xmlStream, model) {
    const dates = ['created', 'modified', 'lastPrinted'].filter(name => isNoNumber(model[name]));
    render.call(this, xmlStream, dates.reduce((all, name) => ({...all, [name]: undefined}), model));
  });

  // a file without a theme
  replace(load('xlsx/xlsx').prototype, 'addThemes', addThemes => function(zip, model) {
    const themes = Object.keys(model.themes || {}).length ? model.themes : {theme1: load('xlsx/xml/theme1')};
    return addThemes.call(this, zip, {...model, themes});
  });

  // <b val="0"/>
  replace(load('xlsx/xform/simple/boolean-xform').prototype, 'parseOpen', parseOpen => function(node) {
    parseOpen.call(this, node);
    if (['0', 'false'].includes(node.attributes[this.attr])) this.model = false;
  });
};

correct(name => require(`exceljs-original/lib/${name}`)); // eslint-disable-line import/no-dynamic-require

module.exports = correct;
