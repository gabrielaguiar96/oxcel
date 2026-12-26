// The faults of the original ExcelJS that oxcel corrects, put right in the original too. So the tests
// that compare both see all the other differences. Each one has its own test somewhere else.
const {ValueType} = require('exceljs-original/lib/doc/enums');
const colCache = require('exceljs-original/lib/utils/col-cache');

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

  // _x0041_ in a text
  replace(load('xlsx/xform/strings/text-xform').prototype, 'render', render => function(xmlStream, model) {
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

  // properties that are not in the models
  const {prototype: core} = load('xlsx/xform/core/core-xform');
  replace(core, 'parseOpen', parseOpen => function(node) {
    if (!this.parser && !/coreProperties$/.test(node.name) && !this.map[node.name]) {
      let depth = 0;
      this.parser = {parseOpen: () => depth++, parseText() {}, parseClose: () => --depth > 0};
    }
    return parseOpen.call(this, node);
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
