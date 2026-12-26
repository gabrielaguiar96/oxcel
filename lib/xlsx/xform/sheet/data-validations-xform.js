const BaseXform = require('../base-xform');
const DataValidations = require('../../../doc/data-validations');
const lazy = require('../../../utils/lazy')({
  _: () => require('../../../utils/under-dash'),
  utils: () => require('../../../utils/utils'),
  colCache: () => require('../../../utils/col-cache'),
  MoveFormula: () => require('../../../utils/move-formula'),
  XmlStream: () => require('../../../utils/xml-stream'),
});

const {originOf, setOrigin, rangeOf, piecesOf} = DataValidations;

function assign(definedName, attributes, name, defaultValue) {
  const value = attributes[name];
  if (value !== undefined) {
    definedName[name] = value;
  } else if (defaultValue !== undefined) {
    definedName[name] = defaultValue;
  }
}

function assignBool(definedName, attributes, name, defaultValue) {
  const value = attributes[name];
  if (value !== undefined) {
    definedName[name] = lazy.utils.parseBoolean(value);
  } else if (defaultValue !== undefined) {
    definedName[name] = defaultValue;
  }
}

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
  return `${lazy.utils.dateToExcel(value instanceof Date ? value : new Date(value), date1904)}`;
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

// Excel 2010 and later write a list whose items have commas in another way too, `1,"2,3"`, and this is
// what they show. Here it is `listItems`, and it counts as long as the formula has the same values
const X12AC = 'http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac';
const COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const isSameList = ({type, listItems, formulae: [formula] = []}) =>
  type === 'list' &&
  typeof listItems === 'string' &&
  typeof formula === 'string' &&
  formula.startsWith('"') &&
  formula.replace(/"/g, '') === listItems.replace(/"/g, '');

// What a rule is in the file: its attributes and the texts of its formulas
const describe = (value, date1904) => {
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
  const formulae = (value.formulae || []).map(formula => {
    if (value.type === 'date') return dateText(formula, date1904);
    if (value.type === 'time') return timeText(formula);
    return formula.toString();
  });
  return isSameList(value) ? {attributes, formulae, listItems: value.listItems} : {attributes, formulae};
};

// The rules of a model as [{sqref, attributes, formulae}]. Cells with the same rule become ranges,
// so that the file is small and Excel opens it fast. No two ranges have a cell in common
const toRules = (model, date1904) => {
  const known = new Map();
  const groups = {};
  const groupOf = (rule, key) => {
    let group = known.get(rule);
    if (!group) {
      const content = describe(rule, date1904);
      checkList(rule, content.formulae, key);
      content.isRelative = content.formulae.some(lazy.MoveFormula.isRelative);
      const origin = content.isRelative ? originOf(rule) : undefined;
      const id = JSON.stringify([content, origin]);
      group = groups[id] || (groups[id] = Object.assign(content, {origin}));
      known.set(rule, group);
    }
    return group;
  };

  const cells = [];
  const ranges = [];
  lazy._.each(model, (rule, key) => {
    const areas = DataValidations.parseAreas(key);
    if (!areas.length || areas.includes(undefined)) {
      if (rule) throw new Error(`Invalid range in data validations: ${key}`);
      return;
    }
    const group = rule ? groupOf(rule, key) : undefined;
    if (DataValidations.isRange(key)) {
      if (group) areas.forEach(area => ranges.push({area, group}));
    } else {
      // a cell without a rule makes a hole in a range
      const {top: row, left: col} = areas[0];
      cells.push({row, col, group});
    }
  });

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
  pieces.forEach(({group, ...area}) => {
    if (!group.origin || !group.origin.sqref.includes(' ')) return;
    if (!byGroup.has(group)) byGroup.set(group, []);
    byGroup.get(group).push(rangeOf(area));
  });
  byGroup.forEach((sqrefs, group) => {
    if (sqrefs.sort().join(' ') === group.origin.sqref.split(' ').sort().join(' ')) whole.add(group);
  });

  const rules = [];
  pieces.forEach(piece => {
    const {group, origin} = piece;
    const {attributes, formulae, listItems} = group;
    if (whole.has(group)) {
      if (!group.isWritten) rules.push({sqref: group.origin.sqref, attributes, formulae, listItems});
      group.isWritten = true;
      return;
    }
    rules.push({
      sqref: rangeOf(piece),
      attributes,
      listItems,
      formulae:
        group.isRelative && origin
          ? formulae.map(formula =>
              lazy.MoveFormula.moveFormula(formula, piece.top - origin.row, piece.left - origin.col)
            )
          : formulae,
    });
  });
  return rules;
};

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
    const rules = toRules(model, date1904);
    if (rules.length) {
      xmlStream.openNode('dataValidations', {count: rules.length});
      rules.forEach(({sqref, attributes, formulae, listItems}) => {
        xmlStream.openNode('dataValidation', {...attributes, sqref});
        if (listItems !== undefined) {
          xmlStream.openNode('mc:AlternateContent', {'xmlns:x12ac': X12AC, 'xmlns:mc': COMPATIBILITY});
          xmlStream.openNode('mc:Choice', {Requires: 'x12ac'});
          xmlStream.leafNode('x12ac:list', null, listItems);
          xmlStream.closeNode();
          xmlStream.openNode('mc:Fallback');
        }
        formulae.forEach((formula, index) => {
          xmlStream.leafNode(`formula${index + 1}`, null, formula);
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

  // The dates that `parse` gives are those of a workbook whose first day is in 1900
  reconcile(model, {date1904}) {
    if (!date1904) return;
    // many cells have the same rule
    new Set(Object.values(model || {})).forEach(({type, formulae}) => {
      if (type !== 'date' || !formulae) return;
      formulae.forEach((value, i) => {
        if (value instanceof Date) formulae[i] = lazy.utils.excelToDate(lazy.utils.dateToExcel(value), true);
      });
    });
  }

  parseOpen(node) {
    switch (node.name.replace(/^\w+:/, '')) {
      case 'dataValidations':
        this.model = {};
        return true;

      case 'dataValidation': {
        this._address = node.attributes.sqref;
        const dataValidation = {type: node.attributes.type || 'any', formulae: []};

        if (node.attributes.type) {
          assignBool(dataValidation, node.attributes, 'allowBlank');
        }
        if (lazy.utils.parseBoolean(node.attributes.showDropDown)) dataValidation.showDropDown = true;
        assign(dataValidation, node.attributes, 'imeMode');
        assignBool(dataValidation, node.attributes, 'showInputMessage');
        assignBool(dataValidation, node.attributes, 'showErrorMessage');

        switch (dataValidation.type) {
          case 'any':
          case 'list':
          case 'custom':
            break;
          default:
            assign(dataValidation, node.attributes, 'operator', 'between');
            break;
        }
        assign(dataValidation, node.attributes, 'promptTitle');
        assign(dataValidation, node.attributes, 'prompt');
        assign(dataValidation, node.attributes, 'errorStyle');
        assign(dataValidation, node.attributes, 'errorTitle');
        assign(dataValidation, node.attributes, 'error');

        this._dataValidation = dataValidation;
        return true;
      }

      case 'formula1':
      case 'formula2':
      case 'f':
      case 'list':
      case 'sqref':
        this._text = [];
        return true;

      default:
        return false;
    }
  }

  parseText(text) {
    if (this._text) {
      this._text.push(text);
    }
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
    switch (name.replace(/^\w+:/, '')) {
      case 'dataValidations':
        return false;
      case 'dataValidation': {
        if (!this._dataValidation.formulae || !this._dataValidation.formulae.length) {
          delete this._dataValidation.formulae;
          delete this._dataValidation.operator;
        }
        // The four known cases: 1. E4:L9 N4:U9  2.E4 L9  3. N4:U9  4. E4
        // What is not a range is left out: 'A2:8-3' is not a request for 83 rows
        const areas = DataValidations.parseAreas(this._address || '').filter(Boolean);
        areas.forEach(area => this._addArea(area, this._dataValidation));
        const {formulae} = this._dataValidation;
        if (areas.length && formulae) {
          setOrigin(this._dataValidation, areas);
        }
        return true;
      }
      case 'formula1':
      case 'formula2': {
        let formula = this._formula === undefined ? this._text.join('') : this._formula;
        // anything else is a formula
        if (NUMBER.test(formula)) {
          switch (this._dataValidation.type) {
            case 'whole':
            case 'textLength':
            case 'decimal':
              formula = Number(formula);
              break;
            case 'date':
              formula = lazy.utils.excelToDate(Number(formula));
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
        this._formula = this._text.join('');
        this._text = undefined;
        return true;
      case 'list':
        this._dataValidation.listItems = this._text.join('');
        this._text = undefined;
        return true;
      case 'sqref':
        this._address = this._text.join('');
        this._text = undefined;
        return true;
      default:
        return true;
    }
  }
}

module.exports = DataValidationsXform;
