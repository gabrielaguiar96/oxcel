// What a file needs of a workbook that keeps nothing of another one: most of those that a program makes. The
// others have the `Plan` of preserve-write.js, that is much more to load
const lazy = require('../utils/lazy')({
  Warnings: () => require('./keep/warnings'),
  PreserveWrite: () => require('./preserve-write'),
});

const MACRO_TYPES = {
  xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  xltm: 'application/vnd.ms-excel.template.macroEnabled.main+xml',
  xlam: 'application/vnd.ms-excel.addin.macroEnabled.main+xml',
};
const MAIN_TYPE = Symbol('main content type');

// The options of `write` for a file name. The type of the content must fit the name, or Excel does
// not open the file
const optionsFor = (filename, options) => {
  if (/\.ods$/i.test(String(filename)) && !(options && options.format !== undefined)) {
    return Object.assign({}, options, {format: 'ods'});
  }
  const [, extension] = /\.(xls[xm]|xlt[xm]|xlam)$/i.exec(String(filename)) || [];
  if (!extension) return options;
  const type = MACRO_TYPES[extension.toLowerCase()];
  const {macros} = options || {};
  if (type) return Object.assign({}, options, {macros: macros === undefined || !!macros, [MAIN_TYPE]: type});
  if (macros) throw new Error(`Excel does not open a .${extension} file with macros. Use a name that ends with .xlsm`);
  return options;
};

// `format` can be 'xlsx', as always, or 'ods'
const isOds = options => {
  const {format} = options || {};
  if (format === undefined || format === 'xlsx' || format === 'ods') return format === 'ods';
  throw new Error(`oxcel does not write the format ${JSON.stringify(format)}. It can be 'xlsx' or 'ods'`);
};

// Has the methods and fields of the other `Plan` that writer.js and the xforms use
class NewPlan {
  constructor(workbook) {
    this.workbook = workbook;
    this.hasMacros = false;
    this.metadata = undefined;
    this.lostFormulas = undefined;
  }

  get warnings() {
    if (!this._warnings) this._warnings = new lazy.Warnings.Warnings();
    return this._warnings;
  }

  addMacroTexts() {}

  prepareNotes() {}

  numberTables(tables) {
    tables.forEach((table, i) => (table.id = i + 1));
  }

  tableXml(xml) {
    return xml;
  }

  vmlOf(worksheet, xml) {
    return xml;
  }

  workbookElements() {
    return undefined;
  }

  prepareParts(model) {
    Object.assign(model, {preservedParts: [], preservedRels: [], pivotCaches: [], rootRels: [], mediaTypes: new Map()});
    this.finish();
  }

  finish() {
    const {workbook} = this;
    if (!workbook.warnings) workbook.warnings = [];
    if (this._warnings) lazy.Warnings.addAll(workbook.warnings, this._warnings.list);
  }
}

const isNewTable = ({preserved, columns = []}) => !preserved && !columns.some(column => column.preserved);

// true if there is nothing in the models but what oxcel writes itself
const isNew = ({preserved, chartsheets, worksheets}, options) =>
  !preserved &&
  !options.macros &&
  !options[MAIN_TYPE] &&
  !(chartsheets && chartsheets.length) &&
  worksheets.every(sheet => !sheet.preserved && sheet.tables.every(isNewTable));

// Before the worksheets are prepared. Gives `model.plan`
const prepareWorkbook = (model, options, workbook) => {
  if (isNew(model, options)) {
    model.plan = new NewPlan(workbook);
    return;
  }
  model.mainType = options[MAIN_TYPE] || (options.macros ? MACRO_TYPES.xlsm : undefined);
  lazy.PreserveWrite.prepareWorkbook(model, options, workbook);
};

// `elements` go into the xml of a part, with the rule of this name
const merge = (xml, elements, name) => {
  if (!elements || !elements.length) return xml;
  return lazy.PreserveWrite.merge(xml, elements, lazy.PreserveWrite.rules[name]);
};

// Other parts point to the name of the first one. A workbook has one theme, and a file may have none
const themeOf = ({themes}) => {
  const {theme1, ...others} = themes || {};
  return theme1 || Object.values(others)[0];
};

module.exports = {optionsFor, isOds, prepareWorkbook, merge, themeOf};
