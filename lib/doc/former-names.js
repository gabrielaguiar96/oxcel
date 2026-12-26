/* eslint-disable max-classes-per-file */
// The names that the sheets of a workbook had before. A formula says the name of a sheet as a text, so after
// `worksheet.name = 'New'` or `removeWorksheet` it can say one that no sheet has.
//
// A formula is read as in the last moment in which there was a sheet for each name in it. If that is now, it stays as
// it is: who writes the formulas again, or gives the old name to another sheet, gets what the formula says. If one of
// its names is gone, it is older than that, and so are the others. This is for all formulas: see `resolve`.
//
// Only the file changes. With `workbook.moveFormulas` a new name goes to all the formulas at once. See
// Worksheet._setName
const {quote} = require('./chart-reference');
const {LOST} = require('../utils/references');
const {changeRule} = require('./follow-splice');
const DataValidations = require('./data-validations');
const {dropTableReferences} = require('../utils/table-references');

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

// `list` has the times in which a sheet had a name: {name, from, to, now}, where `now` is its name of now, or
// {name, from, to, next, previous} if the sheet is gone, with the ones that were around it. Those with `isNow` have no
// `to`. `sheets` are the names of now, in order
class SheetNames {
  constructor(list, sheets = []) {
    this.sheets = sheets.map(name => name.toLowerCase());
    // the formulas and links that stay, but can be older than a name in them
    this.count = {unsure: 0};
    this._times = new Map();
    this._known = new Map();
    const add = entry => {
      const key = entry.name.toLowerCase();
      if (!this._times.has(key)) this._times.set(key, []);
      this._times.get(key).push(entry);
    };
    list.filter(({isNow}) => !isNow).forEach(entry => add({from: 0, to: 1, ...entry}));
    const since = new Map(list.filter(({isNow}) => isNow).map(({name, from}) => [name, from]));
    sheets.forEach(name => add({name, now: name, from: since.get(name) || 0, to: Infinity}));
  }

  // What the names in a formula mean, in small letters: {owners, isUnsure}. `owners` has only those that change, each
  // {now} or {next, previous}. With `keepsGone` a sheet that is gone can still come back
  resolve(names, keepsGone) {
    // a name can have any character in it, also a !
    const id = JSON.stringify([!!keepsGone, names]);
    if (!this._known.has(id)) this._known.set(id, this._resolve(names, keepsGone));
    return this._known.get(id);
  }

  _resolve(names, keepsGone) {
    const known = [...new Set(names)].filter(name => this._times.has(name));
    const times = known.map(name => this._times.get(name));
    // one after the other, the last one first
    const moments = [...new Set(times.flatMap(list => list.map(({to}) => (to === Infinity ? to : to - 1))))]
      .sort((a, b) => (a < b ? 1 : -1))
      .map(moment =>
        times.map(list => list.find(({from, to}) => from <= moment && (moment < to || to === Infinity)))
      )
      .filter(all => all.every(Boolean));
    if (!moments.length && known.length > 1) {
      const each = known.map(name => this.resolve([name], keepsGone));
      return {owners: new Map(each.flatMap(({owners}) => [...owners])), isUnsure: each.some(({isUnsure}) => isUnsure)};
    }
    // a time with no moment in it, see FormerNames.settle
    const [all = times.map(list => list[list.length - 1]), ...others] = moments;
    const owners = new Map();
    all.forEach((owner, i) => {
      const {now} = owner;
      if (now === undefined) {
        const last = times[i][times[i].length - 1];
        // another sheet has the name, and it is in the place of this one if the formula does not know both
        const isTaken = last.to === Infinity;
        if (isTaken ? all.every(other => other.now !== last.now) : keepsGone) return;
      } else if (now.toLowerCase() === known[i]) return;
      owners.set(known[i], owner);
    });
    const isUnsure = others.some(other => other.some(({now}, i) => now !== undefined && now !== all[i].now));
    return {owners, isUnsure};
  }

  // true if no other sheet had this name
  isOnlyOf(name) {
    return (this._times.get(`${name}`.toLowerCase()) || []).length < 2;
  }

  // the name of now of the sheet that `name` means in a formula with these names
  meaning(name, names) {
    const times = this._times.get(name) || [];
    const owner = times.length < 2 ? times[0] : this.resolve(names()).owners.get(name);
    return owner ? owner.now : name;
  }

  // for a model of a workbook, or undefined if there is nothing to do
  static of(model) {
    const {formerNames = [], lostTables, worksheets, chartsheets = [], preserved} = model;
    const losses = lostTables && lostTables.length ? require('./lost-tables').findLosses(model) : undefined;
    if (!formerNames.length && !losses) return undefined;
    const all = [...worksheets, ...chartsheets, ...((preserved && preserved.chartsheets) || [])];
    const names = new SheetNames(formerNames, all.filter(Boolean).map(({name}) => name));
    // the tables that are gone. The names of sheets are the most of the work here, so they are in this class too
    names.losses = losses;
    return names;
  }

  // The text before the cells now: undefined if it stays, or null if the sheets are gone
  _prefix([first, last], owners) {
    const [from, to] = [first, last].map(name => name !== undefined && owners.get(name.toLowerCase()));
    if (!from && !to) return undefined;
    if (last === undefined) return from.now === undefined ? null : prefixOf(from.now);
    const [a, b] = [from ? from.now || from.next : first, to ? to.now || to.previous : last];
    if (a === undefined || b === undefined) return null;
    const isGone = [from, to].some(entry => entry && entry.now === undefined);
    // nothing is left between them
    if (isGone && this.sheets.indexOf(a.toLowerCase()) > this.sheets.indexOf(b.toLowerCase())) return null;
    return prefixOf(a, b);
  }

  // The names of sheets in a formula: [{names, index, end, last}]. The text of the names is from `index` to `end`, and
  // what it is about goes to `last`
  _find(text) {
    const found = [];
    if (typeof text !== 'string' || !text.includes('!')) return found;
    SHEET.lastIndex = 0;
    for (let match = SHEET.exec(text); match; match = SHEET.exec(text)) {
      const [all, quoted, mark, start, plain] = match;
      if (plain === undefined && !mark) continue;
      let {index} = match;
      let names;
      // a file of another program can have a name with a : in it
      if (mark) names = this._times.has(unquote(quoted).toLowerCase()) ? [unquote(quoted)] : unquote(quoted).split(':');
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
      found.push({names, index, end, last: SHEET.lastIndex});
    }
    return found;
  }

  namesIn(text) {
    return this._find(text).flatMap(({names}) => names.map(name => name.toLowerCase()));
  }

  // {text, isLost, isUnsure}: a formula, and if it is about a sheet or a table that is gone. `all` are the names in it,
  // if it is only a part
  look(text, all) {
    const found = this._lookForSheets(text, all);
    const left = this.losses && text ? dropTableReferences(found.text, this.losses) : found.text;
    return left === found.text ? found : {...found, text: left, isLost: true};
  }

  // true if a formula says the name of a sheet, and is about the one that has it now
  isAbout(text, name) {
    // most of them say another one
    if (typeof text !== 'string' || !text.toLowerCase().includes(name.replace(/'/g, '\'\''))) return false;
    const all = this.namesIn(text);
    if (!all.includes(name)) return false;
    const {owners, isUnsure} = this.resolve(all);
    return !owners.has(name) && !isUnsure;
  }

  _lookForSheets(text, all) {
    const found = this._find(text);
    if (!found.length) return {text, isLost: false, isUnsure: false};
    const {owners, isUnsure} = this.resolve(all || this.namesIn(text), this.keepsGone);
    if (isUnsure && !all) this.count.unsure++;
    let isLost = false;
    let result = '';
    let done = 0;
    found.forEach(({names, index, end, last}) => {
      const prefix = this._prefix(names, owners);
      if (prefix === undefined) return;
      result += text.slice(done, index);
      if (prefix === null) isLost = true;
      result += prefix === null ? LOST : prefix;
      done = prefix === null ? last : end;
    });
    return {text: done ? result + text.slice(done) : text, isLost, isUnsure};
  }

  formula(text) {
    return this.look(text).text;
  }

  // a link to a sheet that is gone stays: Excel says so to who clicks on it
  link(target) {
    if (typeof target !== 'string') return target;
    return changeLink(target, name => {
      const key = name.toLowerCase();
      const times = this._times.get(key) || [];
      // no link changes in the workbook, so this is the same with moveFormulas
      const last = times[times.length - 1];
      if (times.some(({now}) => now !== undefined && now !== last.now)) this.count.unsure++;
      return (this.resolve([key]).owners.get(key) || {}).now;
    });
  }

  // a name of the workbook in a model: {name, ranges, formula}
  definedName(entry) {
    if (entry.formula) {
      const {text} = this.look(entry.formula);
      return text === entry.formula ? entry : {...entry, formula: text};
    }
    const names = this.namesIn(entry.ranges.join(','));
    const all = entry.ranges.map(range => this.look(range, names));
    if (all.some(({isUnsure}) => isUnsure)) this.count.unsure++;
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
    // {name, sheet, from, to}. The time is how many changes there were
    this._past = [];
    this._time = 0;
    this.count = {unsure: 0};
  }

  // a new sheet
  start(sheet) {
    sheet._namedAt = ++this._time;
    this._names = undefined;
  }

  // the sheet had this name until now
  add(name, sheet) {
    const from = sheet._namedAt || 0;
    this.start(sheet);
    this._past.push({name, sheet, from, to: this._time});
  }

  // Only its place is left of the sheet, and not its cells
  remove(sheet) {
    this.add(sheet.name, sheet);
    const place = {orderNo: sheet.orderNo};
    this._past.forEach(entry => {
      if (entry.sheet === sheet) entry.sheet = place;
    });
  }

  // true if a sheet that is gone had this name
  isOfGone(name) {
    const key = name.toLowerCase();
    return this._past.some(entry => entry.name.toLowerCase() === key && entry.sheet.name === undefined);
  }

  // all the formulas have the names of now
  settle() {
    this._past.forEach(entry => (entry.from = entry.to));
    this._names = undefined;
  }

  // The names as they are now, also for a change that waits until there are others
  get names() {
    if (!this._names) {
      const {_worksheets: worksheets, _chartsheets: chartsheets, _preserved: preserved} = this.workbook;
      this._names = SheetNames.of({formerNames: this.list, worksheets, chartsheets, preserved});
      if (this._names) this._names.count = this.count;
      this._keys = new Map();
    }
    return this._names;
  }

  // How the formulas can call a sheet, for ../utils/splice-references.js
  keyOf(sheet) {
    const {names, _keys: keys} = this;
    const now = sheet.name.toLowerCase();
    if (!keys.has(sheet)) {
      const is = (name, all) => `${names.meaning(name, all)}`.toLowerCase() === now;
      keys.set(sheet, {
        has: (name, all) => is(name, () => all),
        hasRef: (name, formula) => is(name, () => names.namesIn(formula.text)),
      });
    }
    return keys.get(sheet);
  }

  // for a model, see SheetNames
  get list() {
    const sheets = this.workbook._worksheets.filter(Boolean).sort((a, b) => a.orderNo - b.orderNo);
    const past = this._past.map(({name, sheet, from, to}) => {
      if (sheets.includes(sheet)) return {name, from, to, now: sheet.name};
      const next = sheets.find(({orderNo}) => orderNo > sheet.orderNo);
      const previous = sheets.filter(({orderNo}) => orderNo < sheet.orderNo).pop();
      return {name, from, to, next: next && next.name, previous: previous && previous.name};
    });
    const present = sheets.filter(({_namedAt: from}) => from);
    return past.concat(past.length ? present.map(({name, _namedAt: from}) => ({name, from, isNow: true})) : []);
  }

  set list(list) {
    const find = name => name !== undefined && this.workbook._worksheets.find(sheet => sheet && sheet.name === name);
    list.forEach(({name, now, next, previous, from, to, isNow}) => {
      this._time = Math.max(this._time, from, to || 0);
      if (isNow) {
        if (find(name)) find(name)._namedAt = from;
        return;
      }
      const [after, before] = [find(next), find(previous)];
      const place = before ? before.orderNo + 0.5 : (after ? after.orderNo : 0) - 0.5;
      this._past.push({name, from, to, sheet: find(now) || {orderNo: place}});
    });
  }
}

// what is before a name in a formula. A : is a part of it: Jan:Dec!A1
const IS_BEFORE = new Uint8Array(65536);
[...' \t\r\n"\'!(),;*+-/^&=<>[]{}#@%|'].forEach(sign => (IS_BEFORE[sign.charCodeAt(0)] = 1));

// The names of sheets in a formula, each up to its !, and one time if it is there again right after that
const readNames = text => {
  const names = [];
  let start = 0;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code === 33) {
      const name = text.slice(start, i + 1);
      // not of another workbook: [1]Jan!A1
      if (text.charCodeAt(start - 1) !== 93 && name !== names[names.length - 1]) names.push(name);
      start = i + 1;
    } else if (code === 34) {
      i = text.indexOf('"', i + 1);
      if (i < 0) break;
    } else if (code === 39) {
      start = i;
      i = text.indexOf('\'', i + 1);
      while (i > 0 && text.charCodeAt(i + 1) === 39) i = text.indexOf('\'', i + 2);
      if (i < 0) break;
    } else if (IS_BEFORE[code]) start = i + 1;
  }
  return names;
};

// if `name`, with its !, is before the ! at `i`, and all of it is after `end`
const isJustBefore = (text, i, end, name) => {
  const first = i + 1 - name.length;
  if (first < end || !text.startsWith(name, first)) return false;
  const before = first ? text.charCodeAt(first - 1) : 32;
  return before !== 93 && before !== 39 && IS_BEFORE[before] === 1;
};

// The same as readNames(text) = names, in less time: it goes from ! to !. It can say false where they are the same
const hasNames = (text, names) => {
  let count = 0;
  let end = 0;
  for (let i = text.indexOf('!'); i >= 0; i = text.indexOf('!', end)) {
    const isAgain = count && isJustBefore(text, i, end, names[count - 1]);
    if (!isAgain && (count === names.length || !isJustBefore(text, i, end, names[count++]))) return false;
    end = i + 1;
  }
  return count === names.length && !text.includes('"');
};

// The names of sheets in the formulas that a stream has written. It cannot change them if a sheet gets another name.
// This is for each formula, and most of them are about the same sheets as the one before
class WrittenNames {
  constructor(workbook) {
    this.workbook = workbook;
    // 'Jan! Feb!' => {names, n}: how many formulas have these names in this order
    this._known = new Map();
    this._last = {names: [], n: 0};
    // {n, was}: those that say an old name. `was` has the name and the sheet that had it
    this._old = [];
  }

  add(text) {
    if (typeof text !== 'string' || !text.includes('!')) return;
    if (!hasNames(text, this._last.names)) this._last = this._find(text);
    this._last.n++;
  }

  _find(text) {
    // one column can be about a sheet, and the next one about another
    if (this._known.size < 9) {
      for (const known of this._known.values()) if (hasNames(text, known.names)) return known;
    }
    const names = readNames(text);
    const key = names.join(' ');
    if (!this._known.has(key)) this._known.set(key, {names, n: 0});
    return this._known.get(key);
  }

  addLink(target) {
    changeLink(target, name => this.add(`${quote(name)}!`));
  }

  // the formulas in the rules of formats
  addAll(formattings) {
    const add = formula => {
      this.add(formula);
      return formula;
    };
    (formattings || []).forEach(({rules}) => (rules || []).forEach(rule => rule && changeRule(rule, add)));
  }

  // `sheet` had this name until now
  rename(name, sheet) {
    const key = name.toLowerCase();
    const sheets = this.workbook._worksheets.filter(Boolean);
    const find = one => (one === key ? sheet : sheets.find(({name: now}) => now.toLowerCase() === one));
    this._known.forEach((known, text) => {
      const all = new SheetNames([]).namesIn(text);
      if (!known.n || !all.includes(key)) return;
      this._old.push({n: known.n, was: all.map(one => [one, find(one)])});
      known.n = 0;
    });
  }

  // how many formulas in the file say a name that their sheet does not have
  get oldCount() {
    const isOld = ([name, sheet]) => sheet && sheet.name.toLowerCase() !== name;
    return this._old.reduce((sum, {n, was}) => sum + (was.some(isOld) ? n : 0), 0);
  }
}

module.exports = {SheetNames, FormerNames, WrittenNames, changeLink};
