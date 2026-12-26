const _ = require('../../../utils/under-dash');
const utils = require('../../../utils/utils');
const colCache = require('../../../utils/col-cache');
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

const rangeOf = ({top, left, bottom, right}) => {
  const tl = colCache.encodeAddress(top, left);
  return top === bottom && left === right ? tl : `${tl}:${colCache.encodeAddress(bottom, right)}`;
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
  if (value.showInputMessage) attributes.showInputMessage = '1';
  if (value.promptTitle) attributes.promptTitle = value.promptTitle;
  if (value.prompt) attributes.prompt = value.prompt;
  if (value.showErrorMessage) attributes.showErrorMessage = '1';
  if (value.errorStyle) attributes.errorStyle = value.errorStyle;
  if (value.errorTitle) attributes.errorTitle = value.errorTitle;
  if (value.error) attributes.error = value.error;
  const formulae = (value.formulae || []).map(formula => {
    if (value.type === 'date') {
      return `${utils.dateToExcel(new Date(formula))}`;
    }
    return formula.toString();
  });
  return {attributes, formulae};
};

// The rules of a model as [{sqref, attributes, formulae}]. Cells with the same rule become ranges,
// so that the file is small and Excel opens it fast. No two ranges have a cell in common
const toRules = model => {
  const known = new Map();
  const groups = {};
  const groupOf = rule => {
    let group = known.get(rule);
    if (!group) {
      const content = describe(rule);
      const key = JSON.stringify(content);
      group = groups[key] || (groups[key] = content);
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
    const group = rule ? groupOf(rule) : undefined;
    if (DataValidations.isRange(key)) {
      if (group) areas.forEach(area => ranges.push({area, group}));
    } else {
      // a cell without a rule makes a hole in a range
      const {top: row, left: col} = areas[0];
      cells.set((col * ROW_STEP) + row, {row, col, group});
    }
  });

  const pieces = [];
  const add = (top, left, bottom, right, group) => {
    if (top <= bottom && left <= right) pieces.push({top, left, bottom, right, group});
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
      let from = left;
      for (let i = find(columns, left, x => x.col); i < columns.length && columns[i].col <= right; i++) {
        const {col, rows} = columns[i];
        const first = find(rows, top, x => x);
        const end = find(rows, bottom + 1, x => x);
        count(1 + end - first);
        if (first < end) {
          add(top, from, bottom, col - 1, group);
          let next = top;
          for (let j = first; j < end; j++) {
            add(next, col, rows[j] - 1, col, group);
            next = rows[j] + 1;
          }
          add(next, col, bottom, col, group);
          from = col + 1;
        }
      }
      add(top, from, bottom, right, group);
    });
    pieces.sort((a, b) => a.left - b.left || a.top - b.top);
  }

  return pieces.map(piece => ({
    sqref: rangeOf(piece),
    attributes: piece.group.attributes,
    formulae: piece.group.formulae,
  }));
};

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
    switch (node.name) {
      case 'dataValidations':
        this.model = {};
        return true;

      case 'dataValidation': {
        this._address = node.attributes.sqref;
        const dataValidation = {type: node.attributes.type || 'any', formulae: []};

        if (node.attributes.type) {
          assignBool(dataValidation, node.attributes, 'allowBlank');
        }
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
        this._formula = [];
        return true;

      default:
        return false;
    }
  }

  parseText(text) {
    if (this._formula) {
      this._formula.push(text);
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
    switch (name) {
      case 'dataValidations':
        return false;
      case 'dataValidation': {
        if (!this._dataValidation.formulae || !this._dataValidation.formulae.length) {
          delete this._dataValidation.formulae;
          delete this._dataValidation.operator;
        }
        // The four known cases: 1. E4:L9 N4:U9  2.E4 L9  3. N4:U9  4. E4
        // What is not a range is left out: 'A2:8-3' is not a request for 83 rows
        DataValidations.parseAreas(this._address || '').forEach(area => {
          if (area) this._addArea(area, this._dataValidation);
        });
        return true;
      }
      case 'formula1':
      case 'formula2': {
        let formula = this._formula.join('');
        switch (this._dataValidation.type) {
          case 'whole':
          case 'textLength':
            formula = parseInt(formula, 10);
            break;
          case 'decimal':
            formula = parseFloat(formula);
            break;
          case 'date':
            formula = utils.excelToDate(parseFloat(formula));
            break;
          default:
            break;
        }
        this._dataValidation.formulae.push(formula);
        this._formula = undefined;
        return true;
      }
      default:
        return true;
    }
  }
}

module.exports = DataValidationsXform;
