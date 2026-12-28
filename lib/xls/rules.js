// The data validations and conditional formats of an .xls as those of ExcelJS
/* eslint-disable no-bitwise */
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');

const rangeOf = (ranges, i) => {
  const [top, , bottom] = ranges.slice(i, i + 4);
  const [left, right] = [ranges[i + 1], ranges[i + 3]].map(col => Math.min(col, 255));
  // in an .xls a whole column ends here, and so does a whole row
  const last = {
    row: top === 0 && bottom === 65535 ? 1048576 : bottom + 1,
    col: left === 0 && right === 255 ? 16384 : right + 1,
  };
  const from = colCache.encodeAddress(top + 1, left + 1);
  const to = colCache.encodeAddress(last.row, last.col);
  return from === to ? from : `${from}:${to}`;
};

// [top, left, bottom, right, ...] => ['A1:B2', ...]
const rangesOf = ranges => {
  const list = [];
  for (let i = 0; i < ranges.length; i += 4) list.push(rangeOf(ranges, i));
  return list;
};

const TYPES = ['any', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'];
const ERROR_STYLES = [undefined, 'warning', 'information'];
const OPERATORS = ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'];
const IME_MODES = [undefined, 'on', 'off', 'disabled', 'hiragana', 'fullKatakana', 'halfKatakana', 'fullAlpha', 'halfAlpha', 'fullHangul', 'halfHangul'];
const IS_NUMBER = /^-?(\d+(\.\d*)?|\.\d+)(E[-+]?\d+)?$/i;

const operandOf = (type, text, date1904) => {
  if (type === 'list') return text.startsWith('"') ? text.replace(/\0/g, ',') : text;
  if (!IS_NUMBER.test(text)) return text;
  if (type === 'date') return utils.toDate(Number(text), date1904, utils.DATE_FORMAT);
  return type === 'whole' || type === 'decimal' || type === 'textLength' ? Number(text) : text;
};

// address => rule, as in lib/doc/data-validations.js. A range is one entry
const validationsOf = (list, date1904) => {
  const model = {};
  list.forEach(([flags, promptTitle, errorTitle, prompt, error, ranges, formulas]) => {
    const has = bit => (flags & (1 << bit)) !== 0;
    const type = TYPES[flags & 15];
    if (!type) return;
    const operator = OPERATORS[(flags >> 20) & 15] || 'between';
    const base = {type};
    if (type !== 'any') base.allowBlank = has(8);
    base.showInputMessage = has(18);
    base.showErrorMessage = has(19);
    const isPlain = type === 'any' || type === 'list' || type === 'custom';
    if (!isPlain) base.operator = operator;
    if (promptTitle) base.promptTitle = promptTitle;
    if (prompt) base.prompt = prompt;
    const errorStyle = ERROR_STYLES[(flags >> 4) & 7];
    if (errorStyle) base.errorStyle = errorStyle;
    if (errorTitle) base.errorTitle = errorTitle;
    if (error) base.error = error;
    // true if there is no arrow, as in the file
    if (type === 'list' && has(9)) base.showDropDown = true;
    const imeMode = IME_MODES[(flags >> 10) & 255];
    if (imeMode) base.imeMode = imeMode;

    const count = !isPlain && (operator === 'between' || operator === 'notBetween') ? 2 : 1;
    const rules = formulas.map(pair => {
      if (type === 'any') return base;
      const formulae = pair.slice(0, count).filter(text => text !== null);
      return {...base, formulae: formulae.map(text => operandOf(type, text, date1904))};
    });
    rangesOf(ranges).forEach((range, i) => (model[range] = rules[i] || rules[0]));
  });
  return Object.keys(model).length ? model : undefined;
};

const COMPARISONS = [undefined, 'between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'];
const TEXTS = ['containsText', 'notContainsText', 'beginsWith', 'endsWith'];
const CELLS = {9: 'containsBlanks', 10: 'notContainsBlanks', 11: 'containsErrors', 12: 'notContainsErrors'};
const PERIODS = {
  15: 'today',
  16: 'tomorrow',
  17: 'yesterday',
  18: 'last7Days',
  19: 'lastMonth',
  20: 'nextMonth',
  21: 'thisWeek',
  22: 'nextWeek',
  23: 'lastWeek',
  24: 'thisMonth',
};
const AVERAGES = {25: [true, false], 26: [false, false], 29: [true, true], 30: [false, true]};
const VALUES = {1: 'num', 2: 'min', 3: 'max', 4: 'percent', 5: 'percentile', 7: 'formula'};
const ICONS = [
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3TrafficLights',
  '3TrafficLights2',
  '3Signs',
  '3Symbols',
  '3Symbols2',
  '4Arrows',
  '4ArrowsGray',
  '4RedToBlack',
  '4Rating',
  '4TrafficLights',
  '5Arrows',
  '5ArrowsGray',
  '5Rating',
  '5Quarters',
];

const cfvoOf = ([kind, formula, number]) => {
  const type = VALUES[kind];
  if (formula !== null) return {type, value: IS_NUMBER.test(formula) ? Number(formula) : formula};
  return number === undefined ? {type} : {type, value: number};
};

// a kind, a value and how much lighter or darker
const colorOf = (hex, styles) => {
  const bytes = Buffer.from(hex, 'hex');
  return styles.fullColor(bytes.readUInt32LE(0), bytes.readUInt32LE(4), bytes.readDoubleLE(8));
};

// the rules that only have formulas. `template` says what the user chose for one
const formulaRule = (kind, operator, template, parameters, formulas) => {
  const formulae = formulas.filter(text => text !== null);
  if (kind === 1) return COMPARISONS[operator] && {type: 'cellIs', operator: COMPARISONS[operator], formulae};
  if (kind !== 2) return undefined;
  const parameter = parameters.length > 1 ? parameters.readUInt16LE(0) : 0;
  if (template === 8 && TEXTS[parameter]) {
    // the text is only in the formula
    const [, text] = /"((?:[^"]|"")*)"/.exec(formulae[0]) || [];
    if (text !== undefined) return {type: 'containsText', operator: TEXTS[parameter], text: text.replace(/""/g, '"'), formulae};
  }
  if (CELLS[template]) return {type: 'containsText', operator: CELLS[template], formulae};
  if (PERIODS[template]) return {type: 'timePeriod', timePeriod: PERIODS[template], formulae};
  if (template === 7) return {type: 'uniqueValues'};
  if (template === 27) return {type: 'duplicateValues'};
  if (AVERAGES[template]) {
    const [aboveAverage, equalAverage] = AVERAGES[template];
    const rule = {type: 'aboveAverage', aboveAverage};
    if (equalAverage) rule.equalAverage = true;
    if (parameter) rule.stdDev = parameter;
    return rule;
  }
  return {type: 'expression', formulae};
};

const valueRule = (kind, values, styles) => {
  // a new kind in a record of the old ones
  if (!values) return undefined;
  const [first, second, third, color, ...cfvo] = values;
  switch (kind) {
    case 3: {
      const list = values.slice(1);
      return {
        type: 'colorScale',
        cfvo: list.filter(Array.isArray).map(cfvoOf),
        color: list.filter(value => !Array.isArray(value)).map(hex => colorOf(hex, styles)),
      };
    }
    case 4: {
      const rule = {type: 'dataBar', gradient: true, cfvo: cfvo.map(cfvoOf), color: colorOf(color, styles)};
      if (second !== 10) rule.minLength = second;
      if (third !== 90) rule.maxLength = third;
      if (!(first & 2)) rule.showValue = false;
      if (first & 1) rule.direction = 'rightToLeft';
      return rule;
    }
    case 5:
      return {type: 'top10', rank: second, percent: !!(first & 2), bottom: !(first & 1)};
    case 6: {
      const rule = {type: 'iconSet', iconSet: ICONS[first], reverse: !!(second & 4), showValue: !(second & 1), cfvo: []};
      for (let i = 2; i < values.length; i += 2) {
        const value = cfvoOf(values[i]);
        if (!values[i + 1]) value.gte = false;
        rule.cfvo.push(value);
      }
      return rule.iconSet && rule;
    }
    default:
      return undefined;
  }
};

const NONE = Buffer.alloc(0);

// {conditionalFormattings, lost}
const conditionsOf = (list, styles) => {
  const groups = [];
  const byId = new Map();
  const rules = [];
  list.forEach(([what, id, ...rest]) => {
    if (what === 'group') {
      const group = {ranges: rangesOf(rest[0]), old: []};
      groups.push(group);
      byId.set(id, group);
      return;
    }
    const group = byId.get(id);
    if (!group) return;
    if (what === 'more') {
      const [index, priority, flags, template, parameters, look] = rest;
      const rule = group.old[index];
      if (rule) {
        Object.assign(rule, {priority, stopIfTrue: !!(flags & 2), template, parameters});
        if (look) rule.look = look;
      }
      return;
    }
    const [kind, operator, formulas, look, priority, flags, template, parameters, values] = rest;
    const rule = {group, kind, operator, formulas, look, template: undefined, parameters: '', values, order: rules.length};
    // Excel 2003 looks for the first rule that is true
    if (priority === undefined) group.old.push(Object.assign(rule, {stopIfTrue: true}));
    else Object.assign(rule, {priority, stopIfTrue: !!(flags & 2), template, parameters});
    rules.push(rule);
  });

  const conditionalFormattings = [];
  let lost = 0;
  const after = Number.MAX_SAFE_INTEGER;
  rules.sort((a, b) => (a.priority || after) - (b.priority || after) || a.order - b.order);
  let count = 0;
  rules.forEach(({group, kind, operator, formulas, look, stopIfTrue, template, parameters, values}) => {
    const parameterBytes = parameters ? Buffer.from(parameters, 'hex') : NONE;
    let style;
    const add = (ref, formula) => {
      const rule =
        kind < 3 ? formulaRule(kind, operator, template, parameterBytes, formula) : valueRule(kind, values, styles);
      if (!rule) return false;
      if (kind < 3 || kind === 5) {
        style = style || styles.differential(Buffer.from(look, 'hex'));
        rule.style = style;
      }
      rule.priority = ++count;
      if (stopIfTrue && kind !== 3 && kind !== 4 && kind !== 6) rule.stopIfTrue = true;
      const last = conditionalFormattings[conditionalFormattings.length - 1];
      if (last && last.ref === ref) last.rules.push(rule);
      else conditionalFormattings.push({ref, rules: [rule]});
      return true;
    };
    const isGood =
      formulas.length > 1
        ? group.ranges.map((ref, i) => add(ref, formulas[i])).every(Boolean)
        : add(group.ranges.join(' '), formulas[0]);
    if (!isGood) lost++;
  });
  return {conditionalFormattings, lost};
};

module.exports = {validationsOf, conditionsOf, ICONS};
