// The conditional formats and the validations of an .ods
const {childrenOf, childOf} = require('./xml');
const {toExcel, areaOf, splitAt, UnknownFormula} = require('./formulas');
const {readText} = require('./texts');
const {colorOf} = require('./styles');
const {isTrue} = require('./units');
const {moveFormula} = require('../utils/move-formula');
const colCache = require('../utils/col-cache');
const {excelToDate} = require('../utils/utils');

const n2l = col => colCache.n2l(col);
const rangeOf = ({top, left, bottom, right}) => {
  const first = `${n2l(left)}${top}`;
  return top === bottom && left === right ? first : `${first}:${n2l(right)}${bottom}`;
};

// The areas of the cells with something in common. They come row by row, and those in a column become one
class Areas {
  constructor() {
    this.byKey = new Map();
    this.open = new Map();
  }

  add(key, top, left, bottom, right) {
    const place = `${left} ${right} ${key}`;
    const before = this.open.get(place);
    if (before && before.bottom === top - 1) {
      before.bottom = bottom;
      return;
    }
    const area = {top, left, bottom, right};
    this.open.set(place, area);
    if (!this.byKey.has(key)) this.byKey.set(key, []);
    this.byKey.get(key).push(area);
  }
}

// The two of `f(a, b)`. LibreOffice has a comma between them, and the others a semicolon
const argumentsOf = text => {
  const list = [''];
  let depth = 0;
  let quote;
  for (const char of text) {
    if (quote) {
      if (char === quote) quote = undefined;
    } else if (char === '"' || char === '\'') {
      quote = char;
    } else if ('([{'.includes(char)) {
      depth++;
    } else if (')]}'.includes(char)) {
      depth--;
    } else if (!depth && (char === ',' || char === ';')) {
      list.push('');
      continue;
    }
    list[list.length - 1] += char;
  }
  return list.map(item => item.trim());
};

const OPERATORS = {
  '=': 'equal',
  '!=': 'notEqual',
  '<>': 'notEqual',
  '<': 'lessThan',
  '>': 'greaterThan',
  '<=': 'lessThanOrEqual',
  '>=': 'greaterThanOrEqual',
};
const COMPARISON = /^(<=|>=|!=|<>|<|>|=)\s*([^]+)$/;
const withoutPrefix = text => (text || '').trim().replace(/^(?:of|oooc|msoxl):=?/, '');
// `name(...)` => what is inside
const inside = (text, name) => {
  const start = `${name}(`;
  return text.startsWith(start) && text.endsWith(')') ? text.slice(start.length, -1) : undefined;
};
const NUMBER = /^-?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?$/i;

class Rules {
  constructor({styles, rename, date1904, warn}) {
    this.styles = styles;
    this.rename = rename;
    this.date1904 = date1904;
    this.warn = warn;
    this.dxfs = new Map();
    this.validations = new Map();
  }

  // a formula of the cell `base` as it is at the start of `area`
  _formula(text, base, {top, left}) {
    const formula = toExcel(withoutPrefix(text), this.rename);
    return base ? moveFormula(formula, top - base.row, left - base.col) : formula;
  }

  // 'Sheet.A1' => {row, col}
  _baseOf(text) {
    if (!text) return undefined;
    try {
      const {top: row, left: col} = areaOf(text, this.rename);
      return {row, col};
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      return undefined;
    }
  }

  _style(name) {
    if (!this.dxfs.has(name))
      this.dxfs.set(name, name === undefined ? {} : this.styles.ruleOf(name));
    return this.dxfs.get(name);
  }

  // tries, and tells what cannot be here
  _try(kind, action) {
    try {
      return action();
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      this.warn(kind);
      return undefined;
    }
  }

  // ===========================================================================================
  // Conditional formats

  // what a condition is here, without its style. `text` is as in calcext:value
  _condition(text, base, area) {
    const formula = value => this._formula(value, base, area);
    const [, sign, value] = COMPARISON.exec(text) || [];
    if (sign) return {type: 'cellIs', operator: OPERATORS[sign], formulae: [formula(value)]};
    for (const [name, operator] of [
      ['between', 'between'],
      ['not-between', 'notBetween'],
    ]) {
      const both = inside(text, name);
      if (both !== undefined)
        return {type: 'cellIs', operator, formulae: argumentsOf(both).slice(0, 2).map(formula)};
    }
    const own = inside(text, 'formula-is');
    if (own !== undefined) return {type: 'expression', formulae: [formula(own)]};
    for (const name of ['top-elements', 'bottom-elements', 'top-percent', 'bottom-percent']) {
      const rank = inside(text, name);
      if (rank !== undefined) {
        const [side, kind] = name.split('-');
        return {
          type: 'top10',
          rank: parseInt(rank, 10) || 10,
          percent: kind === 'percent',
          bottom: side === 'bottom',
        };
      }
    }
    const texts = {
      'begins-with': 'beginsWith',
      'ends-with': 'endsWith',
      'contains-text': 'containsText',
      'not-contains-text': 'notContainsText',
    };
    for (const name of Object.keys(texts)) {
      const words = inside(text, name);
      if (words !== undefined) return this._textCondition(texts[name], formula(words), area);
    }
    // some versions of LibreOffice write a ( too
    switch (text.replace(/\($/, '')) {
      case 'duplicate':
        return {type: 'duplicateValues'};
      case 'unique':
        return {type: 'uniqueValues'};
      case 'is-error':
        return {type: 'containsText', operator: 'containsErrors'};
      case 'is-no-error':
        return {type: 'containsText', operator: 'notContainsErrors'};
      case 'above-average':
        return {type: 'aboveAverage'};
      case 'below-average':
        return {type: 'aboveAverage', aboveAverage: false};
      case 'above-equal-average':
        return {type: 'aboveAverage', equalAverage: true};
      case 'below-equal-average':
        return {type: 'aboveAverage', aboveAverage: false, equalAverage: true};
      default:
        throw new UnknownFormula('a condition');
    }
  }

  _textCondition(operator, words, {top, left}) {
    if (/^"(?:[^"]|"")*"$/.test(words)) {
      return {type: 'containsText', operator, text: words.slice(1, -1).replace(/""/g, '"')};
    }
    const cell = `${n2l(left)}${top}`;
    const formula = {
      beginsWith: `LEFT(${cell},LEN(${words}))=${words}`,
      endsWith: `RIGHT(${cell},LEN(${words}))=${words}`,
      containsText: `NOT(ISERROR(SEARCH(${words},${cell})))`,
      notContainsText: `ISERROR(SEARCH(${words},${cell}))`,
    }[operator];
    return {type: 'expression', formulae: [formula]};
  }

  _limitOf({attributes}, base, area) {
    const kind = attributes['calcext:type'];
    const value = attributes['calcext:value'];
    const type = {
      minimum: 'min',
      maximum: 'max',
      'auto-minimum': 'autoMin',
      'auto-maximum': 'autoMax',
      number: 'num',
      percent: 'percent',
      percentile: 'percentile',
      formula: 'formula',
    }[kind];
    if (!type) throw new UnknownFormula('a limit');
    if (/^(?:min|max|auto)/i.test(type)) return {type};
    return {type, value: NUMBER.test(value) ? +value : this._formula(value, base, area)};
  }

  _ruleOf(item, area) {
    const {name, attributes} = item;
    const base = this._baseOf(attributes['calcext:base-cell-address']);
    const limits = tag => childrenOf(item, tag).map(entry => this._limitOf(entry, base, area));
    const isShown = attributes['calcext:show-value'] !== 'false';
    switch (name) {
      case 'calcext:condition':
        return {
          ...this._condition((attributes['calcext:value'] || '').trim(), base, area),
          style: this._style(attributes['calcext:apply-style-name']),
        };
      case 'calcext:date-is': {
        const period = (attributes['calcext:date'] || '').replace(/-(\w)/g, (all, letter) =>
          letter.toUpperCase()
        );
        // Excel has no rule for a year
        const year = {thisYear: '', lastYear: '-1', nextYear: '+1'}[period];
        const cell = `${n2l(area.left)}${area.top}`;
        const rule =
          year === undefined
            ? {type: 'timePeriod', timePeriod: period}
            : {type: 'expression', formulae: [`YEAR(${cell})=YEAR(TODAY())${year}`]};
        return {...rule, style: this._style(attributes['calcext:style'])};
      }
      case 'calcext:color-scale': {
        const entries = childrenOf(item, 'calcext:color-scale-entry');
        const color = entries.map(
          entry => colorOf(entry.attributes['calcext:color']) || {argb: 'FFFFFFFF'}
        );
        return {type: 'colorScale', cfvo: limits('calcext:color-scale-entry'), color};
      }
      case 'calcext:data-bar': {
        const bar = {type: 'dataBar', cfvo: limits('calcext:formatting-entry').slice(0, 2)};
        // older files have the limits in elements with another name
        if (!bar.cfvo.length) bar.cfvo = limits('calcext:data-bar-entry').slice(0, 2);
        if (bar.cfvo.length < 2) throw new UnknownFormula('a limit');
        const number = key => (NUMBER.test(attributes[key] || '') ? +attributes[key] : undefined);
        Object.assign(bar, {
          color: colorOf(attributes['calcext:positive-color']) || {argb: 'FF638EC6'},
          minLength: number('calcext:min-length') || 0,
          maxLength: number('calcext:max-length') || 100,
          gradient: attributes['calcext:gradient'] !== 'false',
          axisPosition:
            {none: 'none', middle: 'middle'}[attributes['calcext:axis-position']] || 'auto',
          direction: 'leftToRight',
        });
        const [negative, axis] = ['negative', 'axis'].map(key =>
          colorOf(attributes[`calcext:${key}-color`])
        );
        if (negative) bar.negativeFillColor = negative;
        if (axis) bar.axisColor = axis;
        if (!isShown) bar.showValue = false;
        return bar;
      }
      case 'calcext:icon-set': {
        const iconSet = attributes['calcext:icon-set-type'];
        const cfvo = limits('calcext:formatting-entry');
        if (
          !/^[345](?:Arrows|ArrowsGray|Flags|TrafficLights1|TrafficLights2|TrafficLights|Signs|Symbols|Symbols2|Rating|RedToBlack|Quarters|Triangles|Stars|Boxes)$/.test(
            iconSet
          )
        ) {
          throw new UnknownFormula('a set of icons');
        }
        const rule = {type: 'iconSet', iconSet, cfvo};
        if (!isShown) rule.showValue = false;
        return rule;
      }
      default:
        return undefined;
    }
  }

  // 'Data.A1:Data.B2 Data.D4' => areas
  areasOf(text) {
    return splitAt((text || '').trim(), ' ')
      .filter(Boolean)
      .map(range => areaOf(range, this.rename));
  }

  // the elements of a sheet
  addFormats(sheet, list) {
    let priority = 0;
    list.forEach(item => {
      const areas = this._try('rules', () =>
        this.areasOf(item.attributes['calcext:target-range-address'])
      );
      if (!areas || !areas.length) return;
      const start = {
        top: Math.min(...areas.map(({top}) => top)),
        left: Math.min(...areas.map(({left}) => left)),
      };
      const rules = item.children
        .filter(({attributes}) => attributes)
        .map(child => this._try('rules', () => this._ruleOf(child, start)))
        .filter(Boolean)
        .map(rule => ({...rule, priority: ++priority}));
      if (rules.length) sheet.addConditionalFormatting({ref: areas.map(rangeOf).join(' '), rules});
    });
  }

  // the formats that are in the styles of the cells, for a file without the elements of LibreOffice
  addMaps(sheet, areas) {
    let priority = 0;
    areas.byKey.forEach((list, name) => {
      const {maps} = this.styles.cellOf(name);
      const start = {
        top: Math.min(...list.map(({top}) => top)),
        left: Math.min(...list.map(({left}) => left)),
      };
      const rules = maps
        .map(({attributes}) =>
          this._try('rules', () => {
            const base = this._baseOf(attributes['style:base-cell-address']);
            const text = withoutPrefix(attributes['style:condition'])
              .replace(/^cell-content\(\)\s*/, '')
              .replace(/^cell-content-is-between/, 'between')
              .replace(/^cell-content-is-not-between/, 'not-between')
              .replace(/^is-true-formula/, 'formula-is');
            return {
              ...this._condition(text, base, start),
              style: this._style(attributes['style:apply-style-name']),
            };
          })
        )
        .filter(Boolean)
        // the first that is true is the only one
        .map(rule => ({...rule, priority: ++priority, stopIfTrue: true}));
      if (rules.length) sheet.addConditionalFormatting({ref: list.map(rangeOf).join(' '), rules});
    });
  }

  // ===========================================================================================
  // Validations

  setValidations(list) {
    list.forEach(item => this.validations.set(item.attributes['table:name'], item));
  }

  _validationOf(item, area) {
    const {attributes} = item;
    const base = this._baseOf(attributes['table:base-cell-address']);
    const formula = text => this._formula(text, base, area);
    const rule = {type: 'any'};
    let text = withoutPrefix(attributes['table:condition']);
    const list = inside(text, 'cell-content-is-in-list');
    const own = inside(text, 'is-true-formula');
    const setValues = (operator, values) => {
      rule.operator = operator;
      rule.formulae = values.map(value => {
        const made = formula(value);
        if (!NUMBER.test(made)) return made;
        return rule.type === 'date' ? excelToDate(+made, this.date1904) : +made;
      });
    };
    if (list !== undefined) {
      const items = argumentsOf(list);
      const isTexts = items.every(value => /^"(?:[^"]|"")*"$/.test(value));
      rule.type = 'list';
      rule.formulae = [
        isTexts ? `"${items.map(value => value.slice(1, -1)).join(',')}"` : formula(items[0]),
      ];
      if (attributes['table:display-list'] === 'none') rule.showDropDown = true;
      // Excel would say that the file is damaged
      if (isTexts && rule.formulae[0].length > 257) throw new UnknownFormula('a long list');
    } else if (own !== undefined) {
      rule.type = 'custom';
      rule.formulae = [formula(own)];
    } else if (text) {
      const kinds = {
        'cell-content-is-whole-number()': 'whole',
        'cell-content-is-decimal-number()': 'decimal',
        'cell-content-is-date()': 'date',
        'cell-content-is-time()': 'time',
        'cell-content-is-text()': 'textLength',
      };
      const kind = Object.keys(kinds).find(start => text.startsWith(start));
      rule.type = kind ? kinds[kind] : 'decimal';
      if (kind) text = text.slice(kind.length).replace(/^\s*and\s*/, '');
      const names = {
        'cell-content-is-between': ['between'],
        'cell-content-is-not-between': ['notBetween'],
        'cell-content-text-length-is-between': ['between', 'textLength'],
        'cell-content-text-length-is-not-between': ['notBetween', 'textLength'],
      };
      const name = Object.keys(names).find(start => inside(text, start) !== undefined);
      const [, start, sign, value] =
        /^(cell-content|cell-content-text-length)\(\)\s*(<=|>=|!=|<>|<|>|=)\s*([^]+)$/.exec(text) ||
        [];
      if (name) {
        const [operator, type = rule.type] = names[name];
        rule.type = type;
        setValues(operator, argumentsOf(inside(text, name)).slice(0, 2));
      } else if (sign) {
        if (start === 'cell-content-text-length') rule.type = 'textLength';
        setValues(OPERATORS[sign], [value]);
      } else if (!text) {
        // any number, or any date
        setValues('greaterThanOrEqual', [
          rule.type === 'date' || rule.type === 'time' ? '0' : '-1E+307',
        ]);
      } else {
        throw new UnknownFormula('a condition');
      }
    }
    if (attributes['table:allow-empty-cell'] !== 'false') rule.allowBlank = true;
    const message = tag => {
      const found = childOf(item, tag);
      return found && {...found.attributes, text: readText(found, () => undefined).text};
    };
    const help = message('table:help-message');
    if (help) {
      if (isTrue(help['table:display'])) rule.showInputMessage = true;
      if (help['table:title']) rule.promptTitle = help['table:title'].slice(0, 32);
      if (help.text) rule.prompt = help.text.slice(0, 255);
    }
    const error = message('table:error-message');
    if (error) {
      if (isTrue(error['table:display'])) rule.showErrorMessage = true;
      const kind = error['table:message-type'];
      if (kind === 'warning' || kind === 'information') rule.errorStyle = kind;
      if (error['table:title']) rule.errorTitle = error['table:title'].slice(0, 32);
      if (error.text) rule.error = error.text.slice(0, 255);
    }
    return rule;
  }

  addValidations(sheet, areas) {
    areas.byKey.forEach((list, name) => {
      const item = this.validations.get(name);
      if (!item) return;
      list.forEach(area => {
        const rule = this._try('validations', () => this._validationOf(item, area));
        if (rule) sheet.dataValidations.add(rangeOf(area), rule);
      });
    });
  }
}

module.exports = {Rules, Areas, rangeOf};
