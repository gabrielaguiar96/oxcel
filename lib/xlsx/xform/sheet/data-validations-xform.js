/* eslint-disable max-classes-per-file */
const BaseXform = require('../base-xform');
const DataValidations = require('../../../doc/data-validations');
const lazy = require('../../../utils/lazy')({
  utils: () => require('../../../utils/utils'),
  colCache: () => require('../../../utils/col-cache'),
  MoveFormula: () => require('../../../utils/move-formula'),
  XmlStream: () => require('../../../utils/xml-stream'),
});

const {originOf, setOrigin, rangeOf, piecesOf, inOrder, parseCell} = DataValidations;

// A rule of a file has an entry for each cell of its ranges, as long as all the rules together have
// no more cells than this. After that, a range is one entry
const MAX_CELLS = 200000;

// ranges in ranges can become so many pieces that no file could take them
const MAX_WORK = 2000000;

const NUMBER = /^\s*[-+]?(\d+(?:\.\d*)?|\.\d+)(e[-+]?\d+)?\s*$/i;
const TIME = /^\s*(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*$/;

// What makes a text a formula, even if `new Date` takes it for a date, as it does with 'B1': a
// function, a name of a sheet, an address, a name, or the number of a day
const FORMULA = /[$!*]|^\s*\d{5}|[\w.]\(|(^|[^\w.])[A-Z]{1,3}[1-9]\d*([^\w.]|$)|^\s*[a-z_\\][\w.]*\s*([-+*/&]|$)/i;
const MONTH_OR_DAY = /^\s*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|sun|mon|tue|wed|thu|fri|sat)[a-z]*\W+\d/i;

const withoutEquals = formula => formula.toString().replace(/^\s*=/, '');

const dateText = (value, date1904) => {
  if (typeof value === 'string') {
    const isFormula = FORMULA.test(value) && !MONTH_OR_DAY.test(value);
    if (isFormula || Number.isNaN(new Date(value).getTime())) return withoutEquals(value);
  }
  const date = value instanceof Date ? value : new Date(value);
  return `${lazy.utils.toNumber(date, date1904, lazy.utils.DATE_FORMAT)}`;
};

// a time is a part of a day
const timeText = value => {
  if (value instanceof Date) {
    const days = lazy.utils.dateToExcel(value);
    return `${days - Math.floor(days)}`;
  }
  const [, hours, minutes, seconds = 0] = TIME.exec(value) || [];
  if (!hours) return withoutEquals(value);
  return `${((hours * 3600) + (minutes * 60) + +seconds) / 86400}`;
};

// Excel repairs a file, and takes the rules away, if the values of a list are a text in the formula
// with more characters than this. A file of another program may have more
const MAX_LIST = 255;

const checkList = (rule, [formula = ''], key) => {
  if (rule.type !== 'list' || formula.length <= MAX_LIST) return;
  const text = formula.trim().replace(/^=\s*/, '');
  if (!text.startsWith('"') || !text.endsWith('"')) return;
  const inner = text.slice(1, -1);
  // two quotes are one character
  const others = inner.replace(/""/g, '');
  const length = (inner.length + others.length) / 2;
  if (others.includes('"') || length <= MAX_LIST || originOf(rule)) return;
  throw new Error(
    `The list of the data validation in ${key} has ${length} characters, and Excel takes ${MAX_LIST}. ` +
      'Put the values in cells, and use their range: formulae: [\'$D$1:$D$20\']'
  );
};

// if a rule with a day before 1900-03-01 was read. Almost no file has one, and then there is nothing to look for
let hasFirstDays = false;

// Excel 2010 and later write a list whose items have commas in another way too, `1,"2,3"`, and this is
// what they show. Here it is `listItems`, and it counts as long as the formula has the same values
const X12AC = 'http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac';
const COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const isSameList = ({listItems, formulae: [formula] = []}) =>
  typeof listItems === 'string' &&
  typeof formula === 'string' &&
  formula.startsWith('"') &&
  formula.replace(/"/g, '') === listItems.replace(/"/g, '');

const textOf = formula => formula.toString();
const sized = text => `${text.length}:${text}`;

// What a rule is in the file, without its formulas. The rules of a sheet have few different ones, and thousands of
// rules may have the same, so its text is made once
class Kind {
  constructor(value) {
    this.value = value;
    const attributes = {};
    if (value.type !== 'any') {
      attributes.type = value.type;
      if (value.operator && value.type !== 'list' && value.operator !== 'between') {
        attributes.operator = value.operator;
      }
      if (value.allowBlank) attributes.allowBlank = '1';
    }
    // in the file too, this one hides the arrow of a list
    if (value.showDropDown) attributes.showDropDown = '1';
    if (value.imeMode) attributes.imeMode = value.imeMode;
    if (value.showInputMessage) attributes.showInputMessage = '1';
    if (value.promptTitle) attributes.promptTitle = value.promptTitle;
    if (value.prompt) attributes.prompt = value.prompt;
    if (value.showErrorMessage) attributes.showErrorMessage = '1';
    if (value.errorStyle) attributes.errorStyle = value.errorStyle;
    if (value.errorTitle) attributes.errorTitle = value.errorTitle;
    if (value.error) attributes.error = value.error;
    this.attributes = attributes;
    // the groups of the rules with one formula, by its text, and all the others by the text of `idOf`
    this.groups = new Map();
    this.others = undefined;
  }

  get id() {
    const {attributes} = this;
    return Object.keys(attributes).reduce((id, name) => `${id}${name}=${sized(`${attributes[name]}`)}`, '');
  }

  // true only if the other rule is of this kind. If not, `id` says it
  has(rule) {
    const {value} = this;
    return (
      value.type === rule.type &&
      value.operator === rule.operator &&
      value.allowBlank === rule.allowBlank &&
      value.showDropDown === rule.showDropDown &&
      value.imeMode === rule.imeMode &&
      value.showInputMessage === rule.showInputMessage &&
      value.promptTitle === rule.promptTitle &&
      value.prompt === rule.prompt &&
      value.showErrorMessage === rule.showErrorMessage &&
      value.errorStyle === rule.errorStyle &&
      value.errorTitle === rule.errorTitle &&
      value.error === rule.error
    );
  }
}

// the texts of its formulas
const textsOf = (rule, date1904) => {
  const {type} = rule;
  const formulae = rule.formulae || [];
  if (type === 'date') return formulae.map(formula => dateText(formula, date1904));
  if (type === 'time') return formulae.map(timeText);
  // as most are
  if (formulae.length === 1 && formulae[0] !== undefined) return [textOf(formulae[0])];
  return formulae.map(textOf);
};

// most formulas are a number
const LETTER = /[a-z:]/i;
const isRelative = formula => LETTER.test(formula) && lazy.MoveFormula.isRelative(formula);

// Rules with the same content. `origin` is of a rule with relative formulas
class Group {
  constructor(kind, formulae, listItems, isMoving, origin) {
    this.kind = kind;
    this.formulae = formulae;
    this.listItems = listItems;
    this.isRelative = isMoving;
    this.origin = origin;
    this.isWritten = false;
  }

  // in the cell at `row` and `col`
  formulaeAt(row, col, origin) {
    const {formulae} = this;
    if (!this.isRelative || !origin) return formulae;
    return formulae.map(formula => lazy.MoveFormula.moveFormula(formula, row - origin.row, col - origin.col));
  }
}

// A cell with a rule, or without one. If all of them stay alone, this is also what the file gets for it
class Place {
  constructor(row, col, group, sqref) {
    this.row = row;
    this.col = col;
    this.group = group;
    this.marked = false;
    this.sqref = sqref;
    this.formulae = undefined;
  }
}

// the same for two rules of a kind only if all is the same
const idOf = (formulae, listItems, origin) => {
  let id = '';
  for (let i = 0; i < formulae.length; i++) id += sized(formulae[i]);
  if (listItems !== undefined) id += `list${sized(listItems)}`;
  return origin ? `${id}${JSON.stringify(origin)}` : id;
};

// The rules of a model as [{sqref, group, formulae}]. Cells with the same rule become ranges,
// so that the file is small and Excel opens it fast. No two ranges have a cell in common
const toRules = (model, keys, date1904) => {
  const kinds = new Map();
  let lastKind;
  const kindOf = rule => {
    if (lastKind && lastKind.has(rule)) return lastKind;
    const kind = new Kind(rule);
    const {id} = kind;
    lastKind = kinds.get(id);
    if (!lastKind) {
      lastKind = kind;
      kinds.set(id, kind);
    }
    return lastKind;
  };

  // only the rules that are there again: to find an object in a Map takes time
  const known = new Map();
  let lastRule;
  let lastGroup;
  // if no two cells have the same rule, and none is without one
  let areAlone = true;
  const groupOf = (rule, key) => {
    if (rule === lastRule) {
      areAlone = false;
      return lastGroup;
    }
    let group = known.size ? known.get(rule) : undefined;
    if (!group) {
      const kind = kindOf(rule);
      const formulae = textsOf(rule, date1904);
      const listItems = rule.type === 'list' && isSameList(rule) ? rule.listItems : undefined;
      checkList(rule, formulae, key);
      const isMoving = formulae.some(isRelative);
      const origin = isMoving ? originOf(rule) : undefined;
      const isUsual = formulae.length === 1 && listItems === undefined && !origin;
      if (!isUsual && !kind.others) kind.others = new Map();
      const groups = isUsual ? kind.groups : kind.others;
      const id = isUsual ? formulae[0] : idOf(formulae, listItems, origin);
      group = groups.get(id);
      if (group) {
        areAlone = false;
        known.set(rule, group);
      } else {
        group = new Group(kind, formulae, listItems, isMoving, origin);
        groups.set(id, group);
      }
    }
    lastRule = rule;
    lastGroup = group;
    return group;
  };

  const cells = [];
  const ranges = [];
  const addCell = ({top: row, left: col}, group, sqref) => cells.push(new Place(row, col, group, sqref));
  keys.forEach(key => {
    const rule = model[key];
    // as almost all of them
    const place = parseCell(key);
    if (place) {
      // a cell without a rule makes a hole in a range
      if (!rule) areAlone = false;
      addCell(place, rule ? groupOf(rule, key) : undefined, key);
      return;
    }
    const areas = DataValidations.parseAreas(key);
    if (!areas.length || areas.includes(undefined)) {
      if (rule) throw new Error(`Invalid range in data validations: ${key}`);
      return;
    }
    const group = rule ? groupOf(rule, key) : undefined;
    // `$A$1` can be a place that is there already
    areAlone = false;
    if (!DataValidations.isRange(key)) addCell(areas[0], group);
    else if (group) areas.forEach(area => ranges.push({area, group}));
  });

  if (areAlone) {
    const places = inOrder(cells);
    places.forEach(place => {
      const {row, col, group} = place;
      place.formulae = group.formulaeAt(row, col, group.origin);
    });
    return places;
  }

  const pieces = [];
  const add = (top, left, bottom, right, group, origin = group.origin) => {
    if (top <= bottom && left <= right) pieces.push({top, left, bottom, right, group, origin});
  };

  const {sorted, pieces: rectangles} = piecesOf(cells);
  rectangles.forEach(({top, left, bottom, right, group}) => group && add(top, left, bottom, right, group));

  // the ranges, without the cells that have an entry of their own
  if (ranges.length) {
    const columns = [];
    sorted.forEach(({row, col}) => {
      const last = columns[columns.length - 1];
      if (last && last.col === col) last.rows.push(row);
      else columns.push({col, rows: [row]});
    });
    columns.sort((a, b) => a.col - b.col);
    let work = 0;
    const count = n => {
      work += n;
      if (work > MAX_WORK) throw new Error('Too many data validations for the same cells');
    };
    // the first position with a value that is not smaller
    const find = (list, value, get) => {
      let from = 0;
      let to = list.length;
      while (from < to) {
        const middle = Math.floor((from + to) / 2);
        if (get(list[middle]) < value) from = middle + 1;
        else to = middle;
      }
      return from;
    };
    ranges.forEach(({area: {top, left, bottom, right}, group}) => {
      const origin = group.origin || {row: top, col: left};
      let from = left;
      for (let i = find(columns, left, x => x.col); i < columns.length && columns[i].col <= right; i++) {
        const {col, rows} = columns[i];
        const first = find(rows, top, x => x);
        const end = find(rows, bottom + 1, x => x);
        count(1 + end - first);
        if (first < end) {
          add(top, from, bottom, col - 1, group, origin);
          let next = top;
          for (let j = first; j < end; j++) {
            add(next, col, rows[j] - 1, col, group, origin);
            next = rows[j] + 1;
          }
          add(next, col, bottom, col, group, origin);
          from = col + 1;
        }
      }
      add(top, from, bottom, right, group, origin);
    });
    pieces.sort((a, b) => a.left - b.left || a.top - b.top);
  }

  // a rule with relative formulas and more than one range stays as it was, if nothing changed
  const whole = new Set();
  const byGroup = new Map();
  pieces.forEach(piece => {
    const {group} = piece;
    if (!group.origin || !group.origin.sqref.includes(' ')) return;
    if (!byGroup.has(group)) byGroup.set(group, []);
    byGroup.get(group).push(rangeOf(piece));
  });
  byGroup.forEach((sqrefs, group) => {
    if (sqrefs.sort().join(' ') === group.origin.sqref.split(' ').sort().join(' ')) whole.add(group);
  });

  const rules = [];
  pieces.forEach(piece => {
    const {group, origin} = piece;
    if (whole.has(group)) {
      if (!group.isWritten) rules.push({sqref: group.origin.sqref, group, formulae: group.formulae});
      group.isWritten = true;
      return;
    }
    rules.push({sqref: rangeOf(piece), group, formulae: group.formulaeAt(piece.top, piece.left, origin)});
  });
  return rules;
};

const TAGS = ['formula1', 'formula2'];

const localOf = name => (name.includes(':') ? name.replace(/^\w+:/, '') : name);

// It reads <x14:dataValidations> of the extensions of Excel too. There the formula is in <xm:f>, and
// the ranges are in <xm:sqref>. All the rules are written in <dataValidations>
class DataValidationsXform extends BaseXform {
  // `budget`: an object that the xforms of all the sheets of a file have in common
  constructor(budget = {}) {
    super();
    if (budget.cells === undefined) budget.cells = MAX_CELLS;
    this.budget = budget;
  }

  get tag() {
    return 'dataValidations';
  }

  render(xmlStream, model, date1904) {
    this.renderKeys(xmlStream, model, Object.keys(model || {}), date1904);
  }

  // `keys` are those of the model: to ask for them takes time if there are many
  renderKeys(xmlStream, model, keys, date1904) {
    const rules = toRules(model, keys, date1904);
    if (rules.length) {
      xmlStream.openNode('dataValidations', {count: rules.length});
      const {toText} = lazy.XmlStream;
      rules.forEach(({sqref, group: {kind, listItems}, formulae}) => {
        if (typeof kind.attributes !== 'string') kind.attributes = toText(kind.attributes);
        // addresses have no character that is not the same in the file
        xmlStream.openNode('dataValidation', `${kind.attributes} sqref="${sqref}"`);
        if (listItems !== undefined) {
          xmlStream.openNode('mc:AlternateContent', {'xmlns:x12ac': X12AC, 'xmlns:mc': COMPATIBILITY});
          xmlStream.openNode('mc:Choice', {Requires: 'x12ac'});
          xmlStream.leafNode('x12ac:list', null, listItems);
          xmlStream.closeNode();
          xmlStream.openNode('mc:Fallback');
        }
        formulae.forEach((formula, index) => {
          xmlStream.leafNode(TAGS[index] || `formula${index + 1}`, null, formula);
        });
        if (listItems !== undefined) {
          xmlStream.closeNode();
          xmlStream.closeNode();
        }
        xmlStream.closeNode();
      });
      xmlStream.closeNode();
    }
  }

  toXml(model, date1904) {
    const xmlStream = new lazy.XmlStream();
    this.render(xmlStream, model, date1904);
    return xmlStream.xml;
  }

  // The dates that `parse` gives are those of a workbook whose first day is in 1900, and right from 1900-03-01 on
  reconcile(model, {date1904}) {
    if (!date1904 && !hasFirstDays) return;
    // many cells have the same rule
    new Set(Object.values(model || {})).forEach(({type, formulae}) => {
      if (type !== 'date' || !formulae) return;
      formulae.forEach((value, i) => {
        if (!(value instanceof Date)) return;
        formulae[i] = lazy.utils.toDate(lazy.utils.dateToExcel(value), date1904, lazy.utils.DATE_FORMAT);
      });
    });
  }

  parseOpen(node) {
    switch (localOf(node.name)) {
      case 'dataValidations':
        this.model = {};
        return true;

      case 'dataValidation': {
        // Each name is here, and not in a function that gets it: of that one Bun takes longer to make fast code
        const {attributes} = node;
        const {utils} = lazy;
        this._address = attributes.sqref;
        const type = attributes.type || 'any';
        const dataValidation = {type, formulae: []};

        if (attributes.type && attributes.allowBlank !== undefined) {
          dataValidation.allowBlank = utils.parseBoolean(attributes.allowBlank);
        }
        if (utils.parseBoolean(attributes.showDropDown)) dataValidation.showDropDown = true;
        if (attributes.imeMode !== undefined) dataValidation.imeMode = attributes.imeMode;
        if (attributes.showInputMessage !== undefined) {
          dataValidation.showInputMessage = utils.parseBoolean(attributes.showInputMessage);
        }
        if (attributes.showErrorMessage !== undefined) {
          dataValidation.showErrorMessage = utils.parseBoolean(attributes.showErrorMessage);
        }
        if (type !== 'any' && type !== 'list' && type !== 'custom') {
          dataValidation.operator = attributes.operator === undefined ? 'between' : attributes.operator;
        }
        if (attributes.promptTitle !== undefined) dataValidation.promptTitle = attributes.promptTitle;
        if (attributes.prompt !== undefined) dataValidation.prompt = attributes.prompt;
        if (attributes.errorStyle !== undefined) dataValidation.errorStyle = attributes.errorStyle;
        if (attributes.errorTitle !== undefined) dataValidation.errorTitle = attributes.errorTitle;
        if (attributes.error !== undefined) dataValidation.error = attributes.error;

        this._dataValidation = dataValidation;
        return true;
      }

      case 'formula1':
      case 'formula2':
      case 'f':
      case 'list':
      case 'sqref':
        this._text = '';
        return true;

      default:
        return false;
    }
  }

  parseText(text) {
    if (this._text !== undefined) this._text += text;
  }

  _addArea(area, dataValidation) {
    const {top, left, bottom, right} = area;
    const cells = (bottom - top + 1) * (right - left + 1);
    if (cells > 1 && cells > this.budget.cells) {
      this.model[rangeOf(area)] = dataValidation;
      return;
    }
    this.budget.cells -= cells;
    for (let col = left; col <= right; col++) {
      for (let row = top; row <= bottom; row++) {
        this.model[lazy.colCache.encodeAddress(row, col)] = dataValidation;
      }
    }
  }

  parseClose(name) {
    switch (localOf(name)) {
      case 'dataValidations':
        return false;
      case 'dataValidation': {
        if (!this._dataValidation.formulae || !this._dataValidation.formulae.length) {
          delete this._dataValidation.formulae;
          delete this._dataValidation.operator;
        }
        // The four known cases: 1. E4:L9 N4:U9  2.E4 L9  3. N4:U9  4. E4
        // What is not a range is left out: 'A2:8-3' is not a request for 83 rows
        // One cell, as most are. Then the address is as the model has it
        const cell = this._address && parseCell(this._address);
        const areas = cell ? [cell] : DataValidations.parseAreas(this._address || '').filter(Boolean);
        if (cell) {
          this.budget.cells--;
          this.model[this._address] = this._dataValidation;
        } else {
          areas.forEach(area => this._addArea(area, this._dataValidation));
        }
        const {formulae} = this._dataValidation;
        if (areas.length && formulae) {
          setOrigin(this._dataValidation, areas);
        }
        return true;
      }
      case 'formula1':
      case 'formula2': {
        let formula = this._formula === undefined ? this._text : this._formula;
        // anything else is a formula
        if (NUMBER.test(formula)) {
          switch (this._dataValidation.type) {
            case 'whole':
            case 'textLength':
            case 'decimal':
              formula = Number(formula);
              break;
            case 'date':
              formula = Number(formula);
              if (formula >= 1 && formula < 60) hasFirstDays = true;
              formula = lazy.utils.excelToDate(formula);
              break;
            default:
              break;
          }
        }
        this._dataValidation.formulae.push(formula);
        this._text = this._formula = undefined;
        return true;
      }
      case 'f':
        this._formula = this._text;
        this._text = undefined;
        return true;
      case 'list':
        this._dataValidation.listItems = this._text;
        this._text = undefined;
        return true;
      case 'sqref':
        this._address = this._text;
        this._text = undefined;
        return true;
      default:
        return true;
    }
  }
}

// for an .ods
DataValidationsXform.rulesOf = toRules;

module.exports = DataValidationsXform;
