// The conditional formats and the validations of a sheet as those of an .ods
const {element} = require('./xml');
const {toOpen, UnknownFormula} = require('./formulas');
const {plain} = require('./write-texts');
const {ICONS} = require('./units');
const {rulesOf} = require('../xlsx/xform/sheet/data-validations-xform');
const {getFormulae} = require('../xlsx/xform/sheet/cf/rules');
const {parseAreas} = require('../doc/data-validations');

const SIGNS = {
  equal: '=',
  notEqual: '!=',
  lessThan: '<',
  greaterThan: '>',
  lessThanOrEqual: '<=',
  greaterThanOrEqual: '>=',
};
const unknown = what => {
  throw new UnknownFormula(what);
};

const TEXT_CONDITIONS = {
  beginsWith: 'begins-with',
  endsWith: 'ends-with',
  containsText: 'contains-text',
  notContainsText: 'not-contains-text',
};
const LIMITS = {
  min: 'minimum',
  max: 'maximum',
  autoMin: 'auto-minimum',
  autoMax: 'auto-maximum',
  num: 'number',
  percent: 'percent',
  percentile: 'percentile',
  formula: 'formula',
};

// 'last7Days' => 'last-7-days'
const dashed = text => text.replace(/([A-Z]|\d+)/g, found => `-${found.toLowerCase()}`);
const quoted = text => `"${`${text}`.replace(/"/g, '""')}"`;

// for a sheet
class RuleWriter {
  // `addressOf(area)` is a place in the sheet, and `open(formula)` a formula as in an .ods
  constructor({styles, colorOf, addressOf, tableOf, date1904, warn, validationNames}) {
    Object.assign(this, {styles, colorOf, addressOf, tableOf, date1904, warn, validationNames});
  }

  // without the of:= at the start
  _open(formula) {
    const text = `${formula}`.replace(/^\s*=/, '').trim();
    return toOpen(text, {tableOf: this.tableOf}).slice(4);
  }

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

  formatsXml(list) {
    const all = list.map(({ref, rules}) => {
      const areas = parseAreas(`${ref}`);
      if (!areas.length || areas.includes(undefined)) return undefined;
      const base = {
        row: Math.min(...areas.map(({top}) => top)),
        col: Math.min(...areas.map(({left}) => left)),
      };
      const address = this.addressOf({
        top: base.row,
        left: base.col,
        bottom: base.row,
        right: base.col,
      });
      return element(
        'calcext:conditional-format',
        {'calcext:target-range-address': areas.map(area => this.addressOf(area, true)).join(' ')},
        [...rules]
          .sort((a, b) => (a.priority || 0) - (b.priority || 0))
          .map(rule => this._try('rules', () => this._ruleXml({...rule, ref}, address)))
      );
    });
    // one without rules is damaged
    const good = all.filter(xml => xml && !xml.endsWith('/>'));
    return good.length ? element('calcext:conditional-formats', undefined, good) : '';
  }

  _ruleXml(rule, address) {
    const isShown = rule.showValue === false ? 'false' : undefined;
    const limit = (name, more) => (item, i) =>
      element(name, {
        'calcext:value': /^(?:min|max|auto)/i.test(item.type) ? '0' : this._limitValue(item),
        'calcext:type': LIMITS[item.type] || unknown('a limit'),
        ...(more && more(i)),
      });
    switch (rule.type) {
      case 'colorScale':
        return element(
          'calcext:color-scale',
          undefined,
          (rule.cfvo || []).map(
            limit('calcext:color-scale-entry', i => ({
              'calcext:color': this.colorOf((rule.color || [])[i] || {}) || '#ffffff',
            }))
          )
        );
      case 'dataBar': {
        const color = value => value && this.colorOf(value);
        const [positive] = [].concat(rule.color);
        return element(
          'calcext:data-bar',
          {
            'calcext:min-length': rule.minLength,
            'calcext:max-length': rule.maxLength,
            'calcext:show-value': isShown,
            'calcext:gradient': rule.gradient === false ? 'false' : undefined,
            'calcext:axis-position': {none: 'none', middle: 'middle'}[rule.axisPosition],
            'calcext:positive-color': color(positive) || '#638ec6',
            'calcext:negative-color': color(rule.negativeFillColor) || '#ff0000',
            'calcext:axis-color': color(rule.axisColor) || '#000000',
          },
          (rule.cfvo || [{type: 'min'}, {type: 'max'}])
            .slice(0, 2)
            .map(limit('calcext:formatting-entry'))
        );
      }
      case 'iconSet': {
        const iconSet = rule.iconSet || '3TrafficLights1';
        if (!ICONS.has(iconSet) || rule.custom || rule.icons || rule.reverse)
          unknown('a set of icons');
        return element(
          'calcext:icon-set',
          {'calcext:icon-set-type': iconSet, 'calcext:show-value': isShown},
          (rule.cfvo || []).map(limit('calcext:formatting-entry'))
        );
      }
      case 'timePeriod':
        if (rule.timePeriod)
          return element('calcext:date-is', {
            'calcext:style': this.styles.ruleOf(rule.style),
            'calcext:date': dashed(rule.timePeriod),
          });
        break;
      default:
    }
    return element('calcext:condition', {
      'calcext:apply-style-name': this.styles.ruleOf(rule.style),
      'calcext:value': this._condition(rule),
      'calcext:base-cell-address': address,
    });
  }

  _limitValue({type, value}) {
    if (value === undefined || value === null) return type === 'formula' ? unknown('a limit') : '0';
    return typeof value === 'number' ? `${value}` : this._open(value);
  }

  _condition(rule) {
    const {type, operator, percent, bottom, rank, text} = rule;
    switch (type) {
      case 'cellIs': {
        const values = (rule.formulae || []).map(value => this._open(value));
        if (operator === 'between' || operator === 'notBetween') {
          if (values.length < 2) unknown('a condition');
          return `${dashed(operator)}(${values[0]},${values[1]})`;
        }
        if (!values.length) unknown('a condition');
        return `${SIGNS[operator] || '='}${values[0]}`;
      }
      case 'top10':
        return `${bottom ? 'bottom' : 'top'}-${percent ? 'percent' : 'elements'}(${rank || 10})`;
      case 'aboveAverage':
        if (rule.stdDev) unknown('a condition');
        return `${rule.aboveAverage === false ? 'below' : 'above'}-${
          rule.equalAverage ? 'equal-' : ''
        }average`;
      case 'duplicateValues':
        return 'duplicate';
      case 'uniqueValues':
        return 'unique';
      default: {
        const kind = type === 'containsText' ? operator : type;
        if (kind === 'containsErrors') return 'is-error';
        if (kind === 'notContainsErrors') return 'is-no-error';
        if (TEXT_CONDITIONS[kind] && text !== undefined)
          return `${TEXT_CONDITIONS[kind]}(${quoted(text)})`;
        const [formula] = getFormulae(rule);
        return formula === undefined
          ? unknown('a condition')
          : `formula-is(${this._open(formula)})`;
      }
    }
  }

  // ===========================================================================================
  // Validations

  // [{top, left, bottom, right, name}], and `xml` gets the elements
  validationsOf(model, xml) {
    const areas = [];
    rulesOf(model, Object.keys(model), this.date1904).forEach(({sqref, group, formulae}) => {
      const own = parseAreas(sqref);
      const [first] = own;
      const made = this._try('validations', () => {
        const condition = this._validation(group.kind.value, formulae);
        return this._validationXml(group.kind.value, condition, first);
      });
      if (!made) return;
      const name = `val${this.validationNames.size + 1}`;
      this.validationNames.add(name);
      xml.push(made(name));
      own.forEach(area => areas.push({...area, name}));
    });
    return areas;
  }

  _validation({type, operator = 'between'}, formulae) {
    if (!type || type === 'any') return undefined;
    if (type === 'custom') return `is-true-formula(${this._open(formulae[0] || 'TRUE')})`;
    if (type === 'list') {
      const [, words] = /^\s*=?\s*"([^]*)"\s*$/.exec(formulae[0] || '') || [];
      const items =
        words === undefined
          ? this._open(formulae[0] || unknown('a list'))
          : words
              .replace(/""/g, '"')
              .split(',')
              .map(item => quoted(item.trim()))
              .join(';');
      return `cell-content-is-in-list(${items})`;
    }
    const values = formulae.map(value => this._open(value));
    if (!values.length) unknown('a condition');
    const start = {
      whole: 'cell-content-is-whole-number()',
      decimal: 'cell-content-is-decimal-number()',
      date: 'cell-content-is-date()',
      time: 'cell-content-is-time()',
    }[type];
    if (!start && type !== 'textLength') unknown('a type');
    const subject = start ? 'cell-content' : 'cell-content-text-length';
    const isBetween = operator === 'between' || operator === 'notBetween';
    if (isBetween && values.length < 2) unknown('a condition');
    const own = isBetween
      ? `${subject}-is-${dashed(operator)}(${values[0]},${values[1]})`
      : `${subject}()${SIGNS[operator] || '='}${values[0]}`;
    return start ? `${start} and ${own}` : own;
  }

  _validationXml(rule, condition, {top, left}) {
    const base = this.addressOf({top, left, bottom: top, right: left});
    const list = rule.showDropDown ? 'none' : 'unsorted';
    const message = (tag, title, text, isShown, kind) =>
      (isShown || title || text) &&
      element(
        tag,
        {
          'table:message-type': kind,
          'table:title': title,
          'table:display': isShown ? 'true' : 'false',
        },
        text && plain(text)
      );
    const children = [
      message('table:help-message', rule.promptTitle, rule.prompt, rule.showInputMessage),
      message(
        'table:error-message',
        rule.errorTitle,
        rule.error,
        rule.showErrorMessage,
        rule.errorStyle || 'stop'
      ),
    ];
    return name =>
      element(
        'table:content-validation',
        {
          'table:name': name,
          'table:condition': condition && `of:${condition}`,
          'table:allow-empty-cell': rule.allowBlank || !condition ? 'true' : 'false',
          'table:display-list': rule.type === 'list' ? list : undefined,
          'table:base-cell-address': base,
        },
        children
      );
  }
}

module.exports = {RuleWriter};
