/* eslint-disable max-classes-per-file */
// The formulas of an .xls that are about a sheet that the file does not have: one with macros of Excel 4.0 in an
// .xlsx, or one that is not read. Excel takes such a sheet for another workbook, and shows an error in place of the
// value. So the file has the last value, the workbook keeps the formula, and a warning has its text
const DefinedNamesXform = require('../xform/book/defined-name-xform');

// how many a warning has, for each sheet
const MAX_CELLS = 100;
const KEY = 'formulas.sheets';

const lower = text => `${text}`.toLowerCase();

// Finds the texts that can have one of these names: almost no formula has one, and to read each takes its time.
// Undefined if there are too many of them, or the one letter that is two in small letters: İ
const FEW = 50;
const WORD = /[^\s'"(),!+\-*/^&=<>{}[\]%:#@]+/g;
const searchOf = names => {
  if (names.length > FEW || names.some(name => name.includes('\u0307'))) return undefined;
  const texts = names.map(name => name.replace(/[\\^$.*+?()[\]{}|]/g, '\\$&').replace(/'/g, '\'\'?'));
  // with `u` it knows the small and large ones of all letters, and takes longer
  return new RegExp(texts.join('|'), names.every(name => /^[ -~]*$/.test(name)) ? 'i' : 'iu');
};

// of one worksheet
class LostOfSheet {
  constructor({sheets, names, search}) {
    this.sheets = sheets;
    this.names = names;
    this._search = search;
    this.count = 0;
    this.cells = [];
    this.formulas = [];
  }

  // false if it is not about them for sure, which takes little time
  canHave(formula) {
    const {names, _search: search} = this;
    if (!search || search.test(formula)) return true;
    return names.size > FEW && (formula.match(WORD) || []).some(word => names.has(word.toLowerCase()));
  }

  has(formula) {
    const {sheets, names} = this;
    if (!this.canHave(formula)) return false;
    if (DefinedNamesXform.sheetsOf(formula).some(name => sheets.has(name))) return true;
    return names.size > 0 && DefinedNamesXform.wordsOf(formula).some(name => names.has(name));
  }

  // if the next one needs its address
  get isOpen() {
    return this.count < MAX_CELLS;
  }

  add(address, formula) {
    if (this.count++ >= MAX_CELLS) return;
    this.cells.push(address);
    this.formulas.push(formula);
  }
}

class LostFormulas {
  // `sheets` are the names that no sheet of the file has. `names` are the defined names that are gone with them:
  // {name, sheetName}, where `sheetName` is the one of the worksheet that has it, or undefined for one of the workbook
  // `used` are the names that the formulas of the file have, or undefined if nobody knows
  constructor(sheets, names, {definedNames, worksheets}, used) {
    this.sheets = new Set(sheets.map(lower));
    this.used = used && new Set(used.map(lower));
    this.own = new Map();
    // the names of each worksheet, and of the workbook with `undefined`, in small letters, and if they are lost
    this.names = new Map([[undefined, new Map()]]);
    names.forEach(({name, sheetName}) => this._setName(name, sheetName, true));
    // the user can have made a new one
    const entries = definedNames.map(({name, localSheetId, formula}) => {
      const owner = (worksheets[localSheetId] || {}).name;
      this._setName(name, owner, false);
      return {name, owner, formula};
    });
    if (names.length) this._followNames(this._reached(entries.filter(({formula}) => formula)));
    // what most sheets have
    this.usual = this._findersOf(this._findable(undefined));
  }

  _setName(name, owner, isLost) {
    if (!this.names.has(owner)) this.names.set(owner, new Map());
    this.names.get(owner).set(lower(name), isLost);
  }

  _lostOf(owner) {
    return [...this.names.get(owner)].filter(([, isLost]) => isLost).map(([name]) => name);
  }

  // the names with a formula that the cells need, also through another name
  _reached(entries) {
    if (!this.used) return entries;
    const byName = new Map();
    entries.forEach(entry => {
      const key = lower(entry.name);
      if (!byName.has(key)) byName.set(key, []);
      byName.get(key).push(entry);
    });
    const reached = [];
    const words = new Set(this.used);
    for (const word of words) {
      (byName.get(word) || []).forEach(entry => {
        reached.push(entry);
        DefinedNamesXform.wordsOf(entry.formula).forEach(other => words.add(other));
      });
    }
    return reached;
  }

  // if the formulas of the file need a name that is lost
  get hasUsedNames() {
    return [...this.names.keys()].some(owner => this._lostOf(owner).some(name => this.used.has(name)));
  }

  // Many names take time in each formula, so these are only the ones that the file needs
  _findable(owner) {
    const names = this._lostOf(owner);
    return this.used && names.length > FEW ? names.filter(name => this.used.has(name)) : names;
  }

  // A name with another one in its formula that is lost is as good as lost. Each is looked at once
  _followNames(entries) {
    const users = new Map();
    entries.forEach(entry =>
      DefinedNamesXform.wordsOf(entry.formula).forEach(word => {
        if (!users.has(word)) users.set(word, []);
        users.get(word).push(entry);
      })
    );
    const queue = [...this.names].flatMap(([owner]) => this._lostOf(owner).map(name => ({name, owner})));
    for (const {name, owner} of queue) {
      (users.get(name) || []).forEach(user => {
        const key = lower(user.name);
        const own = this.names.get(user.owner);
        // the name of the sheet comes before the one of the workbook
        const isIt = owner === user.owner || (owner === undefined && !own.has(name));
        if (!isIt || own.get(key)) return;
        own.set(key, true);
        queue.push({name: key, owner: user.owner});
      });
    }
  }

  _findersOf(names) {
    const {sheets} = this;
    return {sheets, names: new Set(names), search: searchOf([...sheets, ...(names.length > FEW ? [] : names)])};
  }

  // Undefined if no formula can be lost
  static of(model, gone) {
    const {preserved, sheetList, worksheets} = model;
    const {goneSheets, goneNames = [], used} = preserved;
    if (!goneSheets) return undefined;
    const has = new Set((sheetList || worksheets).map(({name}) => lower(name)));
    const sheets = [...goneSheets, ...gone.sheets].filter(name => !has.has(lower(name)));
    if (!sheets.length) return undefined;
    // The engine has seen what the formulas of the file are about. Most workbooks with such a sheet have no formula
    // about it, and need no look at each one. A new formula is as the user wrote it then, as in any other workbook
    const usedSheets = used && new Set(used.sheets.map(lower));
    const isUsed = !used || sheets.some(name => usedSheets.has(lower(name)));
    if (!isUsed && !used.names.length) return undefined;
    // the name of now of each sheet of the file
    const byName = new Map(worksheets.map(({name, preserved: own}) => [(own || {}).sheetName, name]));
    const names = goneNames
      .filter(({sheetName}) => !sheetName || byName.has(sheetName))
      .map(({name, sheetName}) => ({name, sheetName: sheetName && byName.get(sheetName)}));
    const found = new LostFormulas(sheets, [...names, ...gone.names], model, used && used.names);
    return isUsed || found.hasUsedNames ? found : undefined;
  }

  forSheet({name: sheetName}) {
    const {usual, names} = this;
    const its = names.get(sheetName);
    // the one of the sheet comes before the one of the workbook
    const finders = its
      ? this._findersOf([...[...usual.names].filter(name => !its.has(name)), ...this._findable(sheetName)])
      : usual;
    const own = new LostOfSheet(finders);
    this.own.set(sheetName, own);
    return own;
  }

  // the writer can ask for it more than once
  warn(warnings) {
    this.own.forEach(({count, cells, formulas}, name) => {
      if (count) Object.assign(warnings.add(KEY, name), {count, cells, formulas});
    });
  }
}

module.exports = {LostFormulas};
