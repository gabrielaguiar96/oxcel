// What the rules of <conditionalFormatting> and the ones of the extensions (x14) have in common.
// A rule goes to the extensions if it has something that only they know: some bars and icons, and
// all that a file had there, like a formula that looks at another sheet.
const Range = require('../../../../doc/range');
const utils = require('../../../../utils/utils');
const BaseXform = require('../../base-xform');

const EXT_ICONS = ['3Triangles', '3Stars', '5Boxes'];
// what a bar can have only there
const EXT_BAR = [
  'border',
  'borderColor',
  'fillColor',
  'negativeFillColor',
  'negativeBorderColor',
  'negativeBarColorSameAsPositive',
  'negativeBarBorderColorSameAsPositive',
  'axisColor',
  'axisPosition',
  'direction',
  'isDirectionFixed',
];

// in the model the type of all these is `containsText`, and this is the operator
const TEXT_TYPES = [
  'containsText',
  'notContainsText',
  'beginsWith',
  'endsWith',
  'containsBlanks',
  'notContainsBlanks',
  'containsErrors',
  'notContainsErrors',
];
// the operators that the file has too
const TEXT_OPERATORS = {
  containsText: 'containsText',
  notContainsText: 'notContains',
  beginsWith: 'beginsWith',
  endsWith: 'endsWith',
};
const WITHOUT_PARTS = ['top10', 'aboveAverage', 'duplicateValues', 'uniqueValues', 'timePeriod', 'dataBar'];

const isText = rule => TEXT_TYPES.includes(rule.type);
const textOperator = rule => (rule.type === 'containsText' ? rule.operator : rule.type);

// limits that Excel finds
const isAuto = ({type}) => type === 'autoMin' || type === 'autoMax';

const isExt = rule => {
  switch (rule.type) {
    case 'dataBar':
      return (
        !rule.gradient ||
        !!rule.x14Id ||
        EXT_BAR.some(name => rule[name] !== undefined) ||
        (rule.cfvo || []).some(isAuto)
      );
    case 'iconSet':
      return !!(rule.custom || rule.icons || rule.x14Id || EXT_ICONS.includes(rule.iconSet));
    default:
      return !!rule.x14Id;
  }
};

// A bar of a file that has no part in the extensions. It says here what it is in Excel, so that it
// gets no such part, and has the same look if it needs one later
const completeBar = rule => {
  // the other part always has a direction
  if (rule.type !== 'dataBar' || rule.direction !== undefined) return;
  delete rule.x14Id;
  rule.gradient = true;
  if (rule.minLength === undefined) rule.minLength = 10;
  if (rule.maxLength === undefined) rule.maxLength = 90;
};

// a bar has a part in both places
const isPrimitive = rule => rule.type === 'dataBar' || !isExt(rule);

const firstCell = model => new Range(`${model.ref}`.trim().split(/\s+/)[0]).tl;

const getTextFormula = model => {
  if (model.formulae && model.formulae[0]) {
    return model.formulae[0];
  }

  const tl = firstCell(model);
  const operator = textOperator(model);
  if (TEXT_OPERATORS[operator] && model.text === undefined) return undefined;
  const text = `"${`${model.text}`.replace(/"/g, '""')}"`;
  switch (operator) {
    case 'containsText':
      return `NOT(ISERROR(SEARCH(${text},${tl})))`;
    case 'notContainsText':
      return `ISERROR(SEARCH(${text},${tl}))`;
    case 'beginsWith':
      return `LEFT(${tl},LEN(${text}))=${text}`;
    case 'endsWith':
      return `RIGHT(${tl},LEN(${text}))=${text}`;
    case 'containsBlanks':
      return `LEN(TRIM(${tl}))=0`;
    case 'notContainsBlanks':
      return `LEN(TRIM(${tl}))>0`;
    case 'containsErrors':
      return `ISERROR(${tl})`;
    case 'notContainsErrors':
      return `NOT(ISERROR(${tl}))`;
    default:
      return undefined;
  }
};

const getTimePeriodFormula = model => {
  if (model.formulae && model.formulae[0]) {
    return model.formulae[0];
  }

  const tl = firstCell(model);
  switch (model.timePeriod) {
    case 'thisWeek':
      return `AND(TODAY()-ROUNDDOWN(${tl},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${tl},0)-TODAY()<=7-WEEKDAY(TODAY()))`;
    case 'lastWeek':
      return `AND(TODAY()-ROUNDDOWN(${tl},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${tl},0)<(WEEKDAY(TODAY())+7))`;
    case 'nextWeek':
      return `AND(ROUNDDOWN(${tl},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${tl},0)-TODAY()<(15-WEEKDAY(TODAY())))`;
    case 'yesterday':
      return `FLOOR(${tl},1)=TODAY()-1`;
    case 'today':
      return `FLOOR(${tl},1)=TODAY()`;
    case 'tomorrow':
      return `FLOOR(${tl},1)=TODAY()+1`;
    case 'last7Days':
      return `AND(TODAY()-FLOOR(${tl},1)<=6,FLOOR(${tl},1)<=TODAY())`;
    case 'lastMonth':
      return `AND(MONTH(${tl})=MONTH(EDATE(TODAY(),0-1)),YEAR(${tl})=YEAR(EDATE(TODAY(),0-1)))`;
    case 'thisMonth':
      return `AND(MONTH(${tl})=MONTH(TODAY()),YEAR(${tl})=YEAR(TODAY()))`;
    case 'nextMonth':
      return `AND(MONTH(${tl})=MONTH(EDATE(TODAY(),0+1)),YEAR(${tl})=YEAR(EDATE(TODAY(),0+1)))`;
    default:
      return undefined;
  }
};

// the formulas of a rule. `rule.ref` must be there
const getFormulae = rule => {
  if (isText(rule)) {
    const formula = getTextFormula(rule);
    // the second one is where the text is, in the extensions
    return formula === undefined ? [] : [formula, ...(rule.formulae || []).slice(1)];
  }
  switch (rule.type) {
    case 'timePeriod':
      return [getTimePeriodFormula(rule)].filter(Boolean);
    case 'expression':
      return (rule.formulae || []).slice(0, 1);
    case 'cellIs':
      return rule.formulae || [];
    default:
      return [];
  }
};

// Excel repairs a file that has a rule without what it needs, or an element without rules
const canRender = rule => {
  if (WITHOUT_PARTS.includes(rule.type)) return true;
  switch (rule.type) {
    case 'colorScale':
      return !!(rule.cfvo && rule.color);
    case 'iconSet':
      return !!rule.cfvo;
    case 'expression':
    case 'cellIs':
      return !!rule.formulae && rule.formulae.length > 0;
    default:
      return getFormulae(rule).length > 0;
  }
};

// the attributes of a rule, but not its number or its id
const getAttributes = rule => {
  if (isText(rule)) {
    const operator = textOperator(rule);
    return {type: operator, operator: TEXT_OPERATORS[operator], text: TEXT_OPERATORS[operator] && rule.text};
  }
  const {type} = rule;
  switch (type) {
    case 'cellIs':
      return {type, operator: rule.operator};
    case 'timePeriod':
      return {type, timePeriod: rule.timePeriod};
    case 'top10':
      return {
        type,
        percent: BaseXform.toBoolAttribute(rule.percent, false),
        bottom: BaseXform.toBoolAttribute(rule.bottom, false),
        rank: BaseXform.toIntValue(rule.rank, 10, true),
      };
    case 'aboveAverage':
      return {
        type,
        aboveAverage: BaseXform.toBoolAttribute(rule.aboveAverage, true),
        equalAverage: BaseXform.toBoolAttribute(rule.equalAverage, false),
        stdDev: rule.stdDev || undefined,
      };
    default:
      return {type};
  }
};

const parseBoolean = value => (value === undefined ? undefined : utils.parseBoolean(value));

const parseAttributes = attributes => ({
  type: TEXT_TYPES.includes(attributes.type) ? 'containsText' : attributes.type,
  operator: TEXT_TYPES.includes(attributes.type) ? attributes.type : attributes.operator,
  priority: BaseXform.toIntValue(attributes.priority),
  stopIfTrue: parseBoolean(attributes.stopIfTrue),
  timePeriod: attributes.timePeriod,
  percent: parseBoolean(attributes.percent),
  bottom: parseBoolean(attributes.bottom),
  rank: BaseXform.toIntValue(attributes.rank),
  aboveAverage: parseBoolean(attributes.aboveAverage),
  equalAverage: parseBoolean(attributes.equalAverage),
  stdDev: BaseXform.toIntValue(attributes.stdDev),
  text: attributes.text,
});

// the limits of a scale, a bar or a set of icons: a number, or the text of a formula
const NUMBER = /^\s*[-+]?(\d+(\.\d*)?|\.\d+)(e[-+]?\d+)?\s*$/i;
const parseLimit = text => (NUMBER.test(text) ? parseFloat(text) : text);

module.exports = {
  isAuto,
  isExt,
  completeBar,
  isPrimitive,
  canRender,
  getFormulae,
  getAttributes,
  parseAttributes,
  parseLimit,
};
