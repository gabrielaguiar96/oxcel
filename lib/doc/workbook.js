'use strict';

// Not in `lazy`: V8 gives more room to new objects after each small collection, so when so much code comes later, the
// first files of 300,000 cells or more took up to 20% longer to read
const Worksheet = require('./worksheet');
const lazy = require('../utils/lazy')({
  DefinedNames: () => require('./defined-names'),
  // a stream does not need it
  XLSX: () => require('../xlsx/xlsx'),
  Chartsheet: () => require('./chartsheet'),
  FormerNames: () => require('./former-names'),
  LostTables: () => require('./lost-tables'),
  AllFormulas: () => require('./all-formulas'),
  Warnings: () => require('../xlsx/keep/warnings').Warnings,
  CSV: () => require('../csv/csv'),
});

// Workbook requirements
//  Load and Save from file and stream
//  Access/Add/Delete individual worksheets
//  Manage String table, Hyperlink table, etc.
//  Manage scaffolding for contained objects to write to/read from

class Workbook {
  constructor() {
    this.category = '';
    this.company = '';
    this.created = new Date();
    this.description = '';
    this.keywords = '';
    this.manager = '';
    this.modified = this.created;
    this.properties = {};
    this.calcProperties = {};
    this._worksheets = [];
    // those of addChartsheet
    this._chartsheets = [];
    this.subject = '';
    this.title = '';
    this.views = [];
    // the font of the cells without one. Without it, Calibri 11 for a new file
    this.defaultFont = undefined;
    this.media = [];
    this.pivotTables = [];
    // what was in a file and is not here, or not in the file that was written. See lib/xlsx/keep/warnings.js
    this.warnings = [];
    // the DefinedNames, when somebody asks for them or a file has one
    this._names = undefined;
    // true: the formulas follow the cells when rows and columns come or go
    this.moveFormulas = false;
    // true: the cells, rows and columns of a file do not share their styles
    this.ownStyles = false;
  }

  get xlsx() {
    if (!this._xlsx) this._xlsx = new lazy.XLSX(this);
    return this._xlsx;
  }

  get csv() {
    if (!this._csv) this._csv = new lazy.CSV(this);
    return this._csv;
  }

  get nextId() {
    // find the next unique spot to add worksheet
    for (let i = 1; i < this._worksheets.length; i++) {
      if (!this._worksheets[i]) {
        return i;
      }
    }
    return this._worksheets.length || 1;
  }

  // With this loop in addWorksheet, V8 makes fast code of all of that for a workbook with many sheets, which takes longer
  _lastOrder() {
    let last = 0;
    for (const sheet of this._worksheets) if (sheet && sheet.orderNo > last) last = sheet.orderNo;
    return last;
  }

  addWorksheet(name, options) {
    const id = this.nextId;

    // if options is a color, call it tabColor (and signal deprecated message)
    if (options) {
      if (typeof options === 'string') {
        // eslint-disable-next-line no-console
        console.trace(
          'tabColor argument is now deprecated. Please use workbook.addWorksheet(name, {properties: { tabColor: { argb: "rbg value" } }'
        );
        options = {
          properties: {
            tabColor: {argb: options},
          },
        };
      } else if (options.argb || options.theme || options.indexed) {
        // eslint-disable-next-line no-console
        console.trace(
          'tabColor argument is now deprecated. Please use workbook.addWorksheet(name, {properties: { tabColor: { ... } }'
        );
        options = {
          properties: {
            tabColor: options,
          },
        };
      }
    }

    const worksheetOptions = Object.assign({}, options, {
      id,
      name,
      orderNo: this._lastOrder() + 1,
      workbook: this,
    });

    const worksheet = new Worksheet(worksheetOptions);

    this._worksheets[id] = worksheet;
    if (this._formerNames) {
      this._formerNames.start(worksheet);
      this._warnOfTaken(worksheet);
    }
    return worksheet;
  }

  // A sheet that is only a chart, after all the others that are there now
  addChartsheet(name, chart, options) {
    const after = this.worksheets.map(({id}) => id);
    const chartsheet = new lazy.Chartsheet(this, {name, chart, options, after});
    this._chartsheets.push(chartsheet);
    return chartsheet;
  }

  // those of addChartsheet. The ones of a file are kept, and are not in this list
  get chartsheets() {
    return [...this._chartsheets];
  }

  removeChartsheet(chartsheet) {
    this._chartsheets = this._chartsheets.filter(own => own !== chartsheet);
  }

  // a sheet of a workbook that gets a model
  _addModel(model, isFile, placeOf) {
    const {id, name, state} = model;
    const worksheet = new Worksheet({id, name, orderNo: placeOf && placeOf(id), state, workbook: this, isFile});
    this._worksheets[id] = worksheet;
    worksheet._setModel(model, undefined, isFile);
  }

  // an error if another sheet has the name
  _checkFreeName(name, sheet) {
    const lower = name.toLowerCase();
    if (this._loading) {
      if ((this._loading.get(lower) || sheet) !== sheet) throw new Error(`Worksheet name already exists: ${name}`);
      this._loading.set(lower, sheet);
      return;
    }
    // a workbook can get hundreds of sheets, one by one
    const check = list => {
      for (const own of list) {
        if (own && own !== sheet && (own._lowerName || own.name.toLowerCase()) === lower) {
          throw new Error(`Worksheet name already exists: ${name}`);
        }
      }
    };
    check(this._worksheets);
    if (this._chartsheets.length) check(this._chartsheets);
    // those that a file has get another name if a worksheet takes it, and a chart sheet does not
    const {chartsheets} = this._preserved || {};
    if (chartsheets && sheet instanceof lazy.Chartsheet) check(chartsheets);
  }

  // `sheet` had this name until now. See former-names.js
  _rememberName(name, sheet) {
    if (!this._formerNames) this._formerNames = new lazy.FormerNames.FormerNames(this);
    this._formerNames.add(name, sheet);
    this._warnOfTaken(sheet);
  }

  // The name of `sheet` is new, and can be that of one that is gone. The formulas that say it are older, and are about
  // `sheet` now
  _warnOfTaken({name}) {
    if (!this._formerNames.isOfGone(name)) return;
    const {names} = this._formerNames;
    const key = name.toLowerCase();
    let count = this._names ? this._names.countOf(key) : 0;
    const look = text => {
      if (names.isAbout(text, key)) count++;
      return {text};
    };
    lazy.AllFormulas.changeAllFormulas(this, Object.create(names, {look: {value: look}}), true);
    // the same formulas again, if a script does this many times
    const warnings = new lazy.Warnings(this.warnings);
    warnings.isAgain = true;
    if (count) warnings.add('formulas.taken', name, count);
  }

  // A table is gone, or only the columns with the names `lost`. See lost-tables.js
  _rememberLoss(table, lost) {
    this._lostTables = lazy.LostTables.addLoss(this._lostTables, lazy.LostTables.lossOf(table, lost));
  }

  get _sheetNames() {
    return this._formerNames && this._formerNames.names;
  }

  // how the formulas can call a sheet: its name in small letters, or what knows the old ones too
  _keyOfSheet(sheet) {
    return this._formerNames ? this._formerNames.keyOf(sheet) : sheet.name.toLowerCase();
  }

  _keyOfName(name) {
    const sheet = this._formerNames && this.getWorksheet(name);
    return sheet ? this._keyOfSheet(sheet) : name.toLowerCase();
  }

  // the worksheet that a formula means with a name
  _sheetOfName(name) {
    const key = name.toLowerCase();
    const now = this._formerNames ? this._formerNames.names.meaning(key, () => [key]) : name;
    return now === undefined ? undefined : this.getWorksheet(now);
  }

  removeWorksheetEx(worksheet) {
    if (!this._formerNames) this._formerNames = new lazy.FormerNames.FormerNames(this);
    this._formerNames.remove(worksheet);
    worksheet.getTables().forEach(table => this._rememberLoss(table));
    // a new worksheet can get its id
    this._chartsheets.forEach(sheet => (sheet.after = sheet.after.filter(id => id !== worksheet.id)));
    delete this._worksheets[worksheet.id];
  }

  removeWorksheet(id) {
    const worksheet = this.getWorksheet(id);
    if (worksheet) {
      worksheet.destroy();
    }
  }

  getWorksheet(id) {
    if (id === undefined) {
      return this._worksheets.find(Boolean);
    }
    if (typeof id === 'number') {
      return this._worksheets[id];
    }
    if (typeof id === 'string') {
      return this._worksheets.find(worksheet => worksheet && worksheet.name === id);
    }
    return undefined;
  }

  get worksheets() {
    // return a clone of _worksheets
    return this._worksheets
      .slice(1)
      .sort((a, b) => a.orderNo - b.orderNo)
      .filter(Boolean);
  }

  eachSheet(iteratee) {
    this.worksheets.forEach(sheet => {
      iteratee(sheet, sheet.id);
    });
  }

  get definedNames() {
    return this._definedNames;
  }

  get _definedNames() {
    if (!this._names) this._names = new lazy.DefinedNames(this);
    return this._names;
  }

  clearThemes() {
    // Note: themes are not an exposed feature, meddle at your peril!
    this._themes = undefined;
  }

  addImage(image) {
    // TODO:  validation?
    const id = this.media.length;
    this.media.push(Object.assign({}, image, {type: 'image'}));
    return id;
  }

  getImage(id) {
    return this.media[id];
  }

  get model() {
    return this._modelWith(worksheet => worksheet.model);
  }

  // false if a user has another `model` for the workbook or a worksheet
  _hasPlainModels() {
    const isPlain = (object, {prototype}) => {
      let owner = object;
      while (!Object.prototype.hasOwnProperty.call(owner, 'model')) owner = Object.getPrototypeOf(owner);
      return owner === prototype;
    };
    return isPlain(this, Workbook) && this.worksheets.every(worksheet => isPlain(worksheet, Worksheet));
  }

  _modelWith(getWorksheetModel) {
    const worksheets = this.worksheets.map(getWorksheetModel);
    const model = {
      creator: this.creator || 'Unknown',
      lastModifiedBy: this.lastModifiedBy || 'Unknown',
      lastPrinted: this.lastPrinted,
      created: this.created,
      modified: this.modified,
      properties: this.properties,
      worksheets,
      sheets: worksheets.filter(Boolean),
      definedNames: this._names ? this._names.getModel(worksheets) : [],
      views: this.views,
      company: this.company,
      manager: this.manager,
      title: this.title,
      subject: this.subject,
      keywords: this.keywords,
      category: this.category,
      description: this.description,
      language: this.language,
      revision: this.revision,
      contentStatus: this.contentStatus,
      themes: this._themes,
      media: this.media,
      pivotTables: this.pivotTables,
      calcProperties: this.calcProperties,
      defaultFont: this.defaultFont,
    };
    // the styles with a name. See ../xlsx/xform/style/styles-xform.js
    if (this._fileStyles) model.fileStyles = this._fileStyles;
    // what came with a file and is not modelled. See ../xlsx/preserve-read.js
    if (this._preserved) model.preserved = this._preserved;
    if (this._protection) model.workbookProtection = this._protection;
    const formerNames = this._formerNames ? this._formerNames.list : [];
    if (formerNames.length) model.formerNames = formerNames;
    if (this._lostTables) model.lostTables = this._lostTables;
    // rows or columns moved under the formulas, and only a program that calculates knows their new results
    if (this._hasOldResults) model.hasOldResults = true;
    if (this._chartsheets.length) model.chartsheets = this._chartsheets.map(sheet => sheet.model);
    return model;
  }

  // The names that were empty in the file, and still are
  _emptyNames() {
    return Object.keys(this._nameless || {}).filter(name => this._nameless[name] && this[name] === '');
  }

  set model(value) {
    this._nameless = {creator: value.creator === '', lastModifiedBy: value.lastModifiedBy === ''};
    this.creator = value.creator;
    this.lastModifiedBy = value.lastModifiedBy;
    this.lastPrinted = value.lastPrinted;
    this.created = value.created;
    this.modified = value.modified;
    this.company = value.company;
    this.manager = value.manager;
    this.title = value.title;
    this.subject = value.subject;
    this.keywords = value.keywords;
    this.category = value.category;
    this.description = value.description;
    this.language = value.language;
    this.revision = value.revision;
    this.contentStatus = value.contentStatus;

    this.properties = value.properties;
    this.calcProperties = value.calcProperties;
    // before the cells, that look for their pictures here
    this.media = value.media || [];
    this._worksheets = [];
    this._chartsheets = [];
    this._formerNames = undefined;
    this._preserved = value.preserved;
    // a file may have many: their names in small letters, and the places of their ids
    this._loading = new Map();
    const places = new Map((value.sheets || []).map(({id}, i) => [id, i]).reverse());
    const placeOf = id => (places.has(id) ? places.get(id) : -1);
    try {
      value.worksheets.forEach(worksheetModel => this._addModel(worksheetModel, value.isFile, value.sheets && placeOf));
    } finally {
      this._loading = undefined;
    }

    (value.chartsheets || []).forEach(sheet => this._chartsheets.push(new lazy.Chartsheet(this, sheet)));

    // the sheets had other names while they were made
    this._formerNames = undefined;
    if (value.formerNames) {
      this._formerNames = new lazy.FormerNames.FormerNames(this);
      this._formerNames.list = value.formerNames;
    }
    this._lostTables = value.lostTables;
    this._hasOldResults = value.hasOldResults;
    if (this._names || (value.definedNames && value.definedNames.length)) {
      this._definedNames.setModel(value.definedNames, value.sheets || value.worksheets, value.isFile);
    }
    this.views = value.views;
    this._themes = value.themes;
    this.pivotTables = value.pivotTables || [];
    this.warnings = [];
    this.defaultFont = value.defaultFont;
    this._fileStyles = value.fileStyles;
    // the lock of the structure in the file
    this._protection = value.workbookProtection;
  }
}

module.exports = Workbook;
