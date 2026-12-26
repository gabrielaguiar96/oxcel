const _ = require('../../../utils/under-dash');
const utils = require('../../../utils/utils');
const colCache = require('../../../utils/col-cache');
const {moveFormula, isRelative} = require('../../../utils/move-formula');
const BaseXform = require('../base-xform');
const DataValidations = require('../../../doc/data-validations');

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
    definedName[name] = utils.parseBoolean(value);
  } else if (defaultValue !== undefined) {
    definedName[name] = defaultValue;
  }
}

// A rule of a file has an entry for each cell of its ranges, as long as all the rules together have
// no more cells than this. After that, a range is one entry
const MAX_CELLS = 200000;

// ranges in ranges can become so many pieces that no file could take them
const MAX_WORK = 2000000;

// (col, row) => one number
const ROW_STEP = 2 ** 21;

const NUMBER = /^\s*[-+]?(\d+(?:\.\d*)?|\.\d+)(e[-+]?\d+)?\s*$/i;
const TIME = /^\s*(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*$/;

// What makes a text a formula, even if `new Date` takes it for a date, as it does with 'B1': a
// function, a name of a sheet, an address, a name, or the number of a day
const FORMULA = /[$!*]|^\s*\d{5}|[\w.]\(|(^|[^\w.])[A-Z]{1,3}[1-9]\d*([^\w.]|$)|^\s*[a-z_\\][\w.]*\s*([-+*/&]|$)/i;
const MONTH_OR_DAY = /^\s*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|sun|mon|tue|wed|thu|fri|sat)[a-z]*\W+\d/i;

const withoutEquals = formula => formula.toString().replace(/^\s*=/, '');

const dateText = value => {
  if (typeof value === 'string') {
    const isFormula = FORMULA.test(value) && !MONTH_OR_DAY.test(value);
    if (isFormula || Number.isNaN(new Date(value).getTime())) return withoutEquals(value);
  }
  return `${utils.dateToExcel(new Date(value))}`;
};

// a time is a part of a day
const timeText = value => {
  if (value instanceof Date) {
    const days = utils.dateToExcel(value);
    return `${days - Math.floor(days)}`;
  }
  const [, hours, minutes, seconds = 0] = TIME.exec(value) || [];
  if (!hours) return withoutEquals(value);
  return `${((hours * 3600) + (minutes * 60) + +seconds) / 86400}`;
};

// rule of a file => {row, col, sqref, formulae}. A relative formula belongs to the first cell of
// the range in the file, and each cell of the range has the same rule
const origins = new WeakMap();

const originOf = rule => {
  const origin = origins.get(rule);
  // the user may have changed the rule since
  return origin && _.isEqual(origin.formulae, rule.formulae) ? origin : undefined;
};

const rangeOf = ({top, left, bottom, right}) => {
  const tl = colCache.encodeAddress(top, left);
  return top === bottom && left === right ? tl : `${tl}:${colCache.encodeAddress(bottom, right)}`;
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

// What a rule is in the file: its attributes and the texts of its formulas
const describe = value => {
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
    if (value.type === 'date') return dateText(formula);
    if (value.type === 'time') return timeText(formula);
    return formula.toString();
  });
  return {attributes, formulae};
};

// The rules of a model as [{sqref, attributes, formulae}]. Cells with the same rule become ranges,
// so that the file is small and Excel opens it fast. No two ranges have a cell in common
const toRules = model => {
  const known = new Map();
  const groups = {};
  const groupOf = (rule, key) => {
    let group = known.get(rule);
    if (!group) {
      const content = describe(rule);
      checkList(rule, content.formulae, key);
      content.isRelative = content.formulae.some(isRelative);
      const origin = content.isRelative ? originOf(rule) : undefined;
      const id = JSON.stringify([content, origin]);
      group = groups[id] || (groups[id] = Object.assign(content, {origin}));
      known.set(rule, group);
    }
    return group;
  };

  const cells = new Map();
  const ranges = [];
  const at = (row, col) => cells.get((col * ROW_STEP) + row);
  _.each(model, (rule, key) => {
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
      cells.set((col * ROW_STEP) + row, {row, col, group});
    }
  });

  const pieces = [];
  const add = (top, left, bottom, right, group, origin = group.origin) => {
    if (top <= bottom && left <= right) pieces.push({top, left, bottom, right, group, origin});
  };

  // the cells, first down and then to the right
  const sorted = [...cells.values()].sort((a, b) =>
    a.col === b.col ? a.row - b.row : _.strcmp(colCache.n2l(a.col), colCache.n2l(b.col))
  );
  const isFree = (row, col, group) => {
    const cell = at(row, col);
    return !!cell && !cell.marked && cell.group === group;
  };
  sorted.forEach(({row, col, group, marked}) => {
    if (marked || !group) return;
    let bottom = row;
    while (isFree(bottom + 1, col, group)) bottom++;
    const isFreeColumn = other => {
      for (let i = row; i <= bottom; i++) {
        if (!isFree(i, other, group)) return false;
      }
      return true;
    };
    let right = col;
    while (isFreeColumn(right + 1)) right++;
    for (let i = row; i <= bottom; i++) {
      for (let j = col; j <= right; j++) at(i, j).marked = true;
    }
    add(row, col, bottom, right, group);
  });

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
    const {attributes, formulae} = group;
    if (whole.has(group)) {
      if (!group.isWritten) rules.push({sqref: group.origin.sqref, attributes, formulae});
      group.isWritten = true;
      return;
    }
    rules.push({
      sqref: rangeOf(piece),
      attributes,
      formulae:
        group.isRelative && origin
          ? formulae.map(formula => moveFormula(formula, piece.top - origin.row, piece.left - origin.col))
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

  render(xmlStream, model) {
    const rules = toRules(model);
    if (rules.length) {
      xmlStream.openNode('dataValidations', {count: rules.length});
      rules.forEach(({sqref, attributes, formulae}) => {
        xmlStream.openNode('dataValidation', {...attributes, sqref});
        formulae.forEach((formula, index) => {
          xmlStream.leafNode(`formula${index + 1}`, null, formula);
        });
        xmlStream.closeNode();
      });
      xmlStream.closeNode();
    }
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
        if (utils.parseBoolean(node.attributes.showDropDown)) dataValidation.showDropDown = true;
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
        this.model[colCache.encodeAddress(row, col)] = dataValidation;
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
          const [{top: row, left: col}] = areas;
          origins.set(this._dataValidation, {row, col, sqref: areas.map(rangeOf).join(' '), formulae: [...formulae]});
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
              formula = utils.excelToDate(Number(formula));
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
