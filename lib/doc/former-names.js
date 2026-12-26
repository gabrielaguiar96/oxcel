/* eslint-disable max-classes-per-file */
// The names that the sheets of a workbook had before. A formula says the name of a sheet as a text, so after
// `worksheet.name = 'New'` or `removeWorksheet` it can say one that no sheet has.
//
// Only such a name changes, and only in the file: who writes the formulas again, or gives the old name to
// another sheet, gets what the formula says. With `workbook.moveFormulas` a new name goes to all the formulas at
// once. See Worksheet._setName
const {quote} = require('./chart-reference');
const {LOST} = require('../utils/references');
const {changeRule} = require('./follow-splice');
const DataValidations = require('./data-validations');

const NAME = '[^\\s\'"!(),;:*+\\-/^&=<>[\\]{}#@%|]{1,255}';
// A text, something in brackets, or a sheet before a !. Two sheets are all from one to the other: Jan:Dec!A1
const SHEET = new RegExp(`"[^"]*"|\\[[^[\\]]*]|'((?:[^']|'')*)'(!?)|(?:(${NAME}):)?(${NAME})!`, 'g');
const CELL = '\\$?[A-Z]{1,3}\\$?\\d{1,7}';
const LINES = '\\$?[A-Z]{1,3}:\\$?[A-Z]{1,3}|\\$?\\d{1,7}:\\$?\\d{1,7}';
// what comes after the !: cells, a name or an error
const PLACE = new RegExp(`(?:${CELL}(?::${CELL})?|${LINES})(?![\\w.(!])#?|#REF!|${NAME}`, 'iy');
const IS_CELL = new RegExp(`^${CELL}$`, 'i');

const prefixOf = (first, last = first) => {
  const [a, b] = [quote(first), quote(last)];
  if (first === last) return `${a}!`;
  return a === first && b === last ? `${a}:${b}!` : `'${`${first}:${last}`.replace(/'/g, '\'\'')}'!`;
};

const unquote = text => text.replace(/''/g, '\'');

const decode = text => {
  try {
    return decodeURIComponent(text);
  } catch (e) {
    return text;
  }
};

// A link to a place of the workbook: '#Sheet!A1', where a name with spaces may have no quotes, or be '%20' in a file.
// `find` gives the name of now, or undefined if the link stays
const changeLink = (target, find) => {
  const [, hash, sheet, place] = /^(#?)(.+)!([^!]+)$/.exec(target) || [];
  if (!sheet || /[[\]]/.test(sheet)) return target;
  const name = /^'.*'$/.test(sheet) ? unquote(sheet.slice(1, -1)) : sheet;
  const known = find(name);
  if (known !== undefined) return known === name ? target : `${hash}${prefixOf(known)}${place}`;
  const other = decode(name);
  const now = other === name ? undefined : find(other);
  return now === undefined || now === other ? target : `${hash}${encodeURI(prefixOf(now))}${place}`;
};

// `list` has what became of each name that no sheet has now: {name, now}, or {name, next, previous} if the sheet
// is gone, with the ones that were around it. `sheets` are the names of now, in order
class SheetNames {
  constructor(list, sheets = []) {
    this.names = new Map(list.map(entry => [entry.name.toLowerCase(), entry]));
    this.sheets = sheets.map(name => name.toLowerCase());
  }

  // for a model of a workbook, or undefined if there is nothing to do
  static of({formerNames, worksheets}) {
    if (!formerNames || !formerNames.length) return undefined;
    return new SheetNames(formerNames, worksheets.filter(Boolean).map(({name}) => name));
  }

  // The text before the cells now: undefined if it stays, or null if the sheets are gone
  _prefix(first, last) {
    const [from, to] = [first, last].map(name => name !== undefined && this.names.get(name.toLowerCase()));
    if (!from && !to) return undefined;
    if (last === undefined) return from.now === undefined ? null : prefixOf(from.now);
    const [a, b] = [from ? from.now || from.next : first, to ? to.now || to.previous : last];
    if (a === undefined || b === undefined) return null;
    const isGone = [from, to].some(entry => entry && entry.now === undefined);
    // nothing is left between them
    if (isGone && this.sheets.indexOf(a.toLowerCase()) > this.sheets.indexOf(b.toLowerCase())) return null;
    return prefixOf(a, b);
  }

  // {text, isLost}: a formula, and if it is about a sheet that is gone
  look(text) {
    if (typeof text !== 'string' || !text.includes('!')) return {text, isLost: false};
    let isLost = false;
    let result = '';
    let done = 0;
    SHEET.lastIndex = 0;
    for (let match = SHEET.exec(text); match; match = SHEET.exec(text)) {
      const [all, quoted, mark, start, plain] = match;
      if (plain === undefined && !mark) continue;
      let {index} = match;
      let names;
      if (mark) names = unquote(quoted).split(':');
      else if (start && !IS_CELL.test(start)) names = [start, plain];
      else {
        // A1:Sheet!B2
        names = [plain];
        index += all.length - plain.length - 1;
      }
      const end = match.index + all.length;
      PLACE.lastIndex = end;
      const [place = ''] = PLACE.exec(text) || [];
      SHEET.lastIndex = end + place.length;
      // of another workbook
      if (names.length > 2 || names[0].includes(']') || text[index - 1] === ']') continue;
      const prefix = this._prefix(...names);
      if (prefix === undefined) continue;
      result += text.slice(done, index);
      if (prefix === null) {
        isLost = true;
        result += LOST;
        done = SHEET.lastIndex;
      } else {
        result += prefix;
        done = end;
      }
    }
    return {text: done ? result + text.slice(done) : text, isLost};
  }

  formula(text) {
    return this.look(text).text;
  }

  // a link to a sheet that is gone stays: Excel says so to who clicks on it
  link(target) {
    if (typeof target !== 'string') return target;
    return changeLink(target, name => (this.names.get(name.toLowerCase()) || {}).now);
  }

  // a name of the workbook in a model: {name, ranges, formula}
  definedName(entry) {
    if (entry.formula) {
      const {text} = this.look(entry.formula);
      return text === entry.formula ? entry : {...entry, formula: text};
    }
    const all = entry.ranges.map(range => this.look(range));
    if (all.every(({text}, i) => text === entry.ranges[i])) return entry;
    // a cell can have its name twice, from before and from after the sheet got another one
    const ranges = [...new Set(all.map(({text}) => text))];
    return all.some(({isLost}) => isLost) ? {...entry, ranges, formula: ranges.join(',')} : {...entry, ranges};
  }

  // The rest gives the same object if nothing changes, and never changes the one that it gets
  rules(formattings) {
    const change = text => this.formula(text);
    return mapSame(formattings, formatting => {
      const {rules} = formatting || {};
      if (!Array.isArray(rules)) return formatting;
      const next = mapSame(rules, rule => (rule ? changeRule(rule, change) : rule));
      return next === rules ? formatting : {...formatting, rules: next};
    });
  }

  validations(model) {
    return model && DataValidations.changeFormulae(model, text => this.formula(text));
  }

  columns(columns) {
    return mapSame(columns, column => {
      let next = column;
      ['calculatedColumnFormula', 'totalsRowFormula'].forEach(key => {
        const text = this.formula(column[key]);
        if (text !== column[key]) next = {...next, [key]: text};
      });
      return next;
    });
  }

  // All in a model that is not in a cell. The model is for a file, and what is in it can be of the user
  changeModel(model) {
    if (model.definedNames) model.definedNames = model.definedNames.map(entry => this.definedName(entry));
    model.worksheets = model.worksheets.map(worksheet => ({
      ...worksheet,
      conditionalFormattings: this.rules(worksheet.conditionalFormattings),
      dataValidations: this.validations(worksheet.dataValidations),
      tables: worksheet.tables.map(table => {
        const columns = this.columns(table.columns);
        return columns === table.columns ? table : {...table, columns};
      }),
    }));
  }
}

function mapSame(list, change) {
  if (!Array.isArray(list)) return list;
  const next = list.map(change);
  return next.some((item, i) => item !== list[i]) ? next : list;
}

// The history of a workbook, or of a WorkbookWriter
class FormerNames {
  constructor(workbook) {
    this.workbook = workbook;
    // the name in small letters => {name, sheet}. Of two sheets, the last one that had it
    this._names = new Map();
    this._keys = new Map();
  }

  add(name, sheet) {
    this._names.set(name.toLowerCase(), {name, sheet});
  }

  // Only its place is left of the sheet, and not its cells
  remove(sheet) {
    const place = {orderNo: sheet.orderNo};
    this._names.forEach(entry => {
      if (entry.sheet === sheet) entry.sheet = place;
    });
    this.add(sheet.name, place);
  }

  // those that no sheet has now
  _free() {
    const {_worksheets: worksheets, _chartsheets: own = [], _preserved: preserved} = this.workbook;
    const {chartsheets: kept = []} = preserved || {};
    const taken = new Set();
    [worksheets, own, kept].forEach(list => list.forEach(sheet => sheet && taken.add(sheet.name.toLowerCase())));
    return [...this._names].filter(([key]) => !taken.has(key)).map(([, entry]) => entry);
  }

  _isThere(sheet) {
    return this.workbook._worksheets[sheet.id] === sheet;
  }

  // How the formulas can call a sheet: its name in small letters, or a Set if there are more. The same names give
  // the same Set
  keyOf(sheet) {
    const names = [sheet.name, ...this._free().filter(entry => entry.sheet === sheet).map(({name}) => name)];
    const all = names.map(name => name.toLowerCase());
    if (all.length === 1) return all[0];
    const id = all.join('!');
    if (!this._keys.has(id)) this._keys.set(id, new Set(all));
    return this._keys.get(id);
  }

  // the sheet that had this name, if it is still there and no other one has the name
  find(name) {
    const key = name.toLowerCase();
    const {sheet} = this._free().find(entry => entry.name.toLowerCase() === key) || {};
    return sheet && this._isThere(sheet) ? sheet : undefined;
  }

  // for a model, see SheetNames
  get list() {
    const free = this._free();
    if (!free.length) return free;
    const sheets = this.workbook._worksheets.filter(Boolean);
    sheets.sort((a, b) => a.orderNo - b.orderNo);
    return free.map(({name, sheet}) => {
      if (this._isThere(sheet)) return {name, now: sheet.name};
      const next = sheets.find(({orderNo}) => orderNo > sheet.orderNo);
      const previous = sheets.filter(({orderNo}) => orderNo < sheet.orderNo).pop();
      return {name, next: next && next.name, previous: previous && previous.name};
    });
  }

  set list(list) {
    const find = name => name !== undefined && this.workbook._worksheets.find(sheet => sheet && sheet.name === name);
    list.forEach(({name, now, next, previous}) => {
      const [after, before] = [find(next), find(previous)];
      const place = before ? before.orderNo + 0.5 : (after ? after.orderNo : 0) - 0.5;
      this.add(name, find(now) || {orderNo: place});
    });
  }
}

module.exports = {SheetNames, FormerNames, changeLink};
