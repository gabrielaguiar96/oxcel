// Filters, conditional formats, validations and sparklines, which more than one part has. A class for each reads the
// records that it knows and gives the XML at the end
const {UnknownFormula, rangeOf} = require('./formula');
const {colorOf, idOf} = require('./styles');
const {element, encodeText} = require('./xml');

const yes = value => (value ? 1 : undefined);
const no = value => (value ? undefined : 0);
const LAST_ROW = 0xfffff;
const LAST_COLUMN = 0x3fff;

// The ranges as text, and the cell that the formulas count from
const readRanges = fields => {
  const list = [];
  const anchor = [LAST_ROW, LAST_COLUMN];
  for (let left = fields.count(16); left > 0; left--) {
    const range = fields.range();
    anchor[0] = Math.min(anchor[0], range[0]);
    anchor[1] = Math.min(anchor[1], range[2]);
    list.push(rangeOf(range));
  }
  return {ref: list.join(' '), anchor: list.length ? anchor : [0, 0]};
};

// What the newer records have at their start. MS-XLSB 2.5.58
const readHeader = (fields, formulas, anchor) => {
  const flags = fields.u32();
  const header = {refs: [], ranges: [], formulas: []};
  if (flags & 1) {
    for (let left = fields.count(20); left > 0; left--) {
      fields.u32();
      header.refs.push(rangeOf(fields.range()));
    }
  }
  if (flags & 2) {
    for (let left = fields.count(8); left > 0; left--) {
      fields.u32();
      header.ranges.push(readRanges(fields));
    }
  }
  if (flags & 4) {
    const from = (header.ranges[0] && header.ranges[0].anchor) || anchor;
    for (let left = fields.count(12); left > 0; left--) {
      fields.u32();
      const [size, more] = [fields.u32(), fields.u32()];
      const tokens = fields.slice(size);
      header.formulas.push(formulas.text(tokens, fields.slice(more), {anchor: from}));
    }
  }
  if (flags & 8) header.relId = fields.chars(fields.u16());
  return header;
};

const FILTER_KINDS = [
  'null',
  'aboveAverage',
  'belowAverage',
  undefined,
  undefined,
  undefined,
  undefined,
  undefined,
  'tomorrow',
  'today',
  'yesterday',
  'nextWeek',
  'thisWeek',
  'lastWeek',
  'nextMonth',
  'thisMonth',
  'lastMonth',
  'nextQuarter',
  'thisQuarter',
  'lastQuarter',
  'nextYear',
  'thisYear',
  'lastYear',
  'yearToDate',
  'Q1',
  'Q2',
  'Q3',
  'Q4',
  ...Array.from({length: 12}, (_, i) => `M${i + 1}`),
];
const COMPARISONS = [
  undefined,
  'lessThan',
  undefined,
  'lessThanOrEqual',
  'greaterThan',
  'notEqual',
  'greaterThanOrEqual',
];
const DATE_PARTS = ['year', 'month', 'day', 'hour', 'minute', 'second'];
const ICON_SETS = [
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3TrafficLights1',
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
  '3Stars',
  '3Triangles',
  '5Boxes',
];
const SORTS = [undefined, 'cellColor', 'fontColor', 'icon'];

// The filter of a sheet or of a table, and the order that somebody chose
class Filters {
  constructor() {
    this.columns = [];
    this.conditions = [];
  }

  take(type, fields) {
    const column = this.columns[this.columns.length - 1];
    switch (type) {
      case 161:
        this.ref = rangeOf(fields.range());
        break;
      case 163: {
        const colId = fields.u32();
        const flags = fields.u16();
        this.columns.push({
          attributes: {
            colId,
            hiddenButton: yes(flags & 1),
            showButton: flags & 2 ? 0 : undefined,
          },
          items: [],
        });
        break;
      }
      case 165:
        if (column)
          Object.assign(column, {
            tag: 'filters',
            tagAttributes: {blank: yes(fields.u32())},
          });
        break;
      case 167:
        if (column) column.items.push(element('filter', {val: fields.text()}));
        break;
      case 168:
        if (column)
          column.items.push(
            element('colorFilter', {
              dxfId: idOf(fields.u32()),
              cellColor: no(fields.u32()),
            })
          );
        break;
      case 169: {
        const [set, icon] = [fields.u32(), fields.i32()];
        if (column)
          column.items.push(
            element('iconFilter', {
              iconSet: ICON_SETS[set] || 'NoIcons',
              iconId: icon < 0 ? undefined : icon,
            })
          );
        break;
      }
      case 170: {
        const flags = fields.u8();
        const [val, limit] = [fields.f64(), fields.f64()];
        const attributes = {
          top: no(flags & 1),
          percent: yes(flags & 2),
          val,
          filterVal: flags & 4 ? limit : undefined,
        };
        if (column) column.items.push(element('top10', attributes));
        break;
      }
      case 171: {
        const kind = fields.u32();
        const isApplied = fields.u8() & 1;
        const [val, maxVal] = [fields.f64(), fields.f64()];
        const attributes = {
          type: FILTER_KINDS[kind] || 'null',
          val: isApplied ? val : undefined,
        };
        // the others are not about two dates
        if (isApplied && kind >= 8 && kind < 24) attributes.maxVal = maxVal;
        if (column) column.items.push(element('dynamicFilter', attributes));
        break;
      }
      case 172:
        if (column)
          Object.assign(column, {
            tag: 'customFilters',
            tagAttributes: {and: yes(fields.u32())},
          });
        break;
      case 174: {
        const [kind, sign] = [fields.u8(), fields.u8()];
        const number = fields.f64();
        let val = ' ';
        if (kind === 4) val = number;
        else if (kind === 6) val = fields.text();
        else if (kind === 8) val = fields.bytes[fields.at - 8] ? 'TRUE' : 'FALSE';
        if (column) column.items.push(element('customFilter', {operator: COMPARISONS[sign], val}));
        break;
      }
      case 175: {
        const [year, month, day, hour, minute, second] = [
          fields.u16(),
          fields.u16(),
          fields.u32(),
          fields.u16(),
          fields.u16(),
          fields.u16(),
        ];
        fields.take(6);
        const depth = fields.u32();
        const values = {year, month, day, hour, minute, second};
        DATE_PARTS.slice(depth + 1).forEach(name => delete values[name]);
        if (column)
          column.items.push(
            element('dateGroupItem', {
              ...values,
              dateTimeGrouping: DATE_PARTS[depth],
            })
          );
        break;
      }
      case 530: {
        const flags = fields.u16();
        this.sort = {
          columnSort: yes(flags & 1),
          caseSensitive: yes(flags & 2),
          sortMethod: flags & 4 ? 'stroke' : undefined,
          ref: rangeOf(fields.range()),
        };
        break;
      }
      case 532: {
        const flags = fields.u16();
        const ref = rangeOf(fields.range());
        const [first, second] = [fields.u32(), fields.u32()];
        const sortBy = SORTS[(flags >> 1) & 15];
        this.conditions.push(
          element('sortCondition', {
            descending: yes(flags & 1),
            sortBy,
            ref,
            customList: fields.textOrNone(),
            dxfId: sortBy && sortBy !== 'icon' ? idOf(first) : undefined,
            iconSet: sortBy === 'icon' ? ICON_SETS[first] : undefined,
            iconId: sortBy === 'icon' ? idOf(second) : undefined,
          })
        );
        break;
      }
      default:
        return false;
    }
    return true;
  }

  // the order is after the filter
  toXml() {
    const columns = this.columns.map(({attributes, tag, tagAttributes, items}) =>
      element('filterColumn', attributes, tag ? element(tag, tagAttributes, items) : items)
    );
    return {
      filter: this.ref !== undefined && element('autoFilter', {ref: this.ref}, columns),
      sort: this.sort && element('sortState', this.sort, this.conditions),
    };
  }
}

const VALUE_KINDS = [
  undefined,
  'num',
  'min',
  'max',
  'percent',
  'percentile',
  undefined,
  'formula',
  'autoMin',
  'autoMax',
];
const RULES = {
  0x07: 'uniqueValues',
  0x08: 'containsText',
  0x09: 'containsBlanks',
  0x0a: 'notContainsBlanks',
  0x0b: 'containsErrors',
  0x0c: 'notContainsErrors',
  0x0f: 'timePeriod',
  0x19: 'aboveAverage',
  0x1a: 'aboveAverage',
  0x1b: 'duplicateValues',
  0x1d: 'aboveAverage',
  0x1e: 'aboveAverage',
};
const TEXT_RULES = [
  ['containsText', 'containsText'],
  ['notContainsText', 'notContains'],
  ['beginsWith', 'beginsWith'],
  ['endsWith', 'endsWith'],
];
const PERIODS = [
  'today',
  'yesterday',
  'last7Days',
  'thisWeek',
  'lastWeek',
  'lastMonth',
  'tomorrow',
  'nextWeek',
  'nextMonth',
  'thisMonth',
];
const OPERATORS = [
  undefined,
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
];
const NEW = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const CELLS = 'http://schemas.microsoft.com/office/excel/2006/main';
const ID = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';

// `x14:` before the names of the newer elements
const elementOf =
  isNew =>
  (tag, ...rest) =>
    element(isNew ? `x14:${tag}` : tag, ...rest);
const formulaXml = (isNew, text) =>
  text !== undefined &&
  (isNew ? `<xm:f>${encodeText(text)}</xm:f>` : `<formula>${encodeText(text)}</formula>`);

// The conditional formats of a sheet, the old ones and those of Excel 2010
class Rules {
  // `looks` are those that only the newer ones have
  constructor(formulas, looks, onLost) {
    Object.assign(this, {formulas, looks, onLost, old: [], recent: []});
  }

  take(type, fields) {
    const {block, rule} = this;
    const isNew = !!(block && block.isNew);
    switch (type) {
      case 461: {
        fields.u32();
        const pivot = yes(fields.u32());
        this.block = {pivot, ...readRanges(fields), rules: []};
        this.old.push(this.block);
        break;
      }
      case 1046: {
        const {ranges} = readHeader(fields, this.formulas);
        fields.u32();
        this.block = {
          isNew: true,
          pivot: yes(fields.u32()),
          ref: '',
          anchor: [0, 0],
          ...ranges[0],
          rules: [],
        };
        this.recent.push(this.block);
        break;
      }
      case 462:
      case 1047:
        this.block = undefined;
        break;
      case 463:
      case 1048:
        if (!block) return true;
        this.rule = undefined;
        this.rule = this.readRule(fields, type === 1048);
        block.rules.push(this.rule);
        break;
      case 464:
      case 1049:
        this.rule = undefined;
        break;
      case 465:
      case 1052: {
        if (!rule) return true;
        if (isNew) fields.u32();
        const set = fields.u32();
        const flags = fields.u16();
        // Excel does the contrary of what 2.4.91 says of `reverse`
        const [custom, isIconOnly, reverse] = isNew
          ? [flags & 1, flags & 2, flags & 4]
          : [0, flags & 2, flags & 4];
        rule.inside = {
          tag: 'iconSet',
          attributes: {
            iconSet: ICON_SETS[set],
            showValue: isIconOnly ? 0 : undefined,
            reverse: yes(reverse),
            custom: yes(custom),
          },
          values: [],
          icons: [],
        };
        break;
      }
      case 467:
      case 1051:
        if (rule) rule.inside = readBar(fields, isNew);
        break;
      case 469:
      case 1157:
        if (rule) rule.inside = {tag: 'colorScale', values: [], colors: []};
        break;
      case 471:
      case 1050:
        if (rule && rule.inside) rule.inside.values.push(this.readValue(fields, type === 1050));
        break;
      case 564:
      case 1055:
        if (type === 1055) fields.u32();
        if (rule && rule.inside) rule.inside.colors.push(colorOf(fields));
        break;
      case 1112: {
        fields.u32();
        const [set, icon] = [fields.u32(), fields.i32()];
        const attributes = {
          iconSet: ICON_SETS[set] || 'NoIcons',
          iconId: Math.max(icon, 0),
        };
        if (rule && rule.inside && rule.inside.icons)
          rule.inside.icons.push(element('x14:cfIcon', attributes));
        break;
      }
      case 1146:
        fields.u32();
        if (rule) rule.newId = fields.guid();
        break;
      default:
        return false;
    }
    return true;
  }

  formula(read) {
    try {
      return read();
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      this.onLost('rules');
      return undefined;
    }
  }

  readRule(fields, isNew) {
    let own = [];
    const {anchor} = this.block;
    if (isNew) own = readHeader(fields, this.formulas, anchor).formulas;
    const [kind, template, look, priority, parameter] = [
      fields.u32(),
      fields.u32(),
      fields.u32(),
      fields.i32(),
      fields.u32(),
    ];
    fields.take(8);
    const flags = fields.u16();
    const sizes = [fields.u32(), fields.u32(), fields.u32()];
    let id;
    if (isNew) {
      fields.u32();
      id = fields.guid();
      if (!fields.u32()) id = undefined;
    }
    const text = fields.textOrNone();
    if (!isNew)
      own = sizes.filter(Boolean).map(() => this.formula(() => this.formulas.read(fields, anchor)));
    const attributes = {
      type: undefined,
      dxfId: isNew ? undefined : idOf(look),
      priority: priority < 0 ? undefined : priority,
      stopIfTrue: yes(flags & 2),
      aboveAverage: undefined,
      percent: undefined,
      bottom: undefined,
      operator: undefined,
      text: undefined,
      timePeriod: undefined,
      rank: undefined,
      stdDev: undefined,
      equalAverage: undefined,
      id,
    };
    if (kind === 1) {
      attributes.type = 'cellIs';
      attributes.operator = OPERATORS[parameter];
    } else if (kind === 3) attributes.type = 'colorScale';
    else if (kind === 4) attributes.type = 'dataBar';
    else if (kind === 6) attributes.type = 'iconSet';
    else if (kind === 5) {
      Object.assign(attributes, {
        type: 'top10',
        percent: yes(flags & 0x10),
        bottom: yes(flags & 8),
        rank: parameter,
      });
    } else {
      attributes.type =
        RULES[template >= 0x0f && template <= 0x18 ? 0x0f : template] || 'expression';
      if (attributes.type === 'containsText') {
        [attributes.type, attributes.operator] = TEXT_RULES[parameter] || TEXT_RULES[0];
        attributes.text = text;
      } else if (attributes.type === 'timePeriod') {
        attributes.timePeriod = PERIODS[parameter];
      } else if (attributes.type === 'aboveAverage') {
        attributes.aboveAverage = no(flags & 4);
        attributes.stdDev = parameter || undefined;
        attributes.equalAverage = yes(template === 0x1d || template === 0x1e);
      }
    }
    return {
      attributes,
      formulas: own,
      look: isNew ? this.looks[look] : undefined,
    };
  }

  readValue(fields, isNew) {
    let own = [];
    const {anchor} = this.block;
    if (isNew) own = readHeader(fields, this.formulas, anchor).formulas;
    const kind = fields.u32();
    const number = fields.f64();
    // it says if `gte` means something
    const saves = fields.u32();
    const isEqual = fields.u32();
    const size = fields.u32();
    let val = own[0];
    if (!isNew && size) val = this.formula(() => this.formulas.read(fields, anchor));
    if (val === undefined && [1, 4, 5].includes(kind)) val = number;
    return {
      type: VALUE_KINDS[kind],
      val,
      gte: saves && !isEqual ? 0 : undefined,
    };
  }

  ruleXml({attributes, formulas, look, inside, newId}, isNew) {
    const named = elementOf(isNew);
    let content;
    if (inside) {
      const values = inside.values.map(({type, val, gte}) =>
        isNew
          ? named(
              'cfvo',
              {type, gte},
              val !== undefined && `<xm:f>${encodeText(String(val))}</xm:f>`
            )
          : named('cfvo', {type, val, gte})
      );
      let colors;
      if (inside.colorTags)
        colors = inside.colors.map(
          (color, i) => color && element(inside.colorTags[i] || 'x14:color', color)
        );
      else colors = (inside.colors || []).map(color => color && named('color', color));
      content = named(inside.tag, inside.attributes, values, colors, inside.icons);
    }
    const known = formulas.filter(text => text !== undefined);
    // a rule without its formula is about nothing
    if (
      known.length < formulas.length ||
      (!content && !known.length && attributes.type === 'expression')
    )
      return undefined;
    return named(
      'cfRule',
      {...attributes, type: attributes.type},
      known.map(text => formulaXml(isNew, text)),
      content,
      look && look.replace(/^<dxf/, '<x14:dxf').replace(/<\/dxf>$/, '</x14:dxf>'),
      newId &&
        `<extLst><ext uri="${ID}" xmlns:x14="${NEW}"><x14:id>${newId}</x14:id></ext></extLst>`
    );
  }

  toXml() {
    const blocks = (list, isNew) =>
      list
        .map(({pivot, ref, rules}) => {
          const inside = rules.map(rule => this.ruleXml(rule, isNew)).filter(Boolean);
          if (!inside.length) return undefined;
          return isNew
            ? element(
                'x14:conditionalFormatting',
                {'xmlns:xm': CELLS, pivot},
                inside,
                `<xm:sqref>${ref}</xm:sqref>`
              )
            : element('conditionalFormatting', {pivot, sqref: ref}, inside);
        })
        .filter(Boolean);
    const recent = blocks(this.recent, true);
    return {
      rules: blocks(this.old, false).join(''),
      ext:
        recent.length > 0 &&
        `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${NEW}">${element(
          'x14:conditionalFormattings',
          undefined,
          recent
        )}</ext>`,
    };
  }
}

const DIRECTIONS = [undefined, 'leftToRight', 'rightToLeft'];
const AXES = [undefined, 'middle', 'none'];
const readBar = (fields, isNew) => {
  if (isNew) fields.u32();
  const [minLength, maxLength, showsValue] = [fields.u8(), fields.u8(), fields.u8()];
  const attributes = {
    minLength: minLength === 10 && !isNew ? undefined : minLength,
    maxLength: maxLength === 90 && !isNew ? undefined : maxLength,
    showValue: no(showsValue),
  };
  const bar = {tag: 'dataBar', attributes, values: [], colors: []};
  if (isNew) {
    const [direction, axis] = [fields.u8(), fields.u8()];
    const flags = fields.u16();
    Object.assign(attributes, {
      border: yes(flags & 1),
      gradient: no(flags & 2),
      direction: DIRECTIONS[direction],
      negativeBarColorSameAsPositive: flags & 4 ? 0 : 1,
      negativeBarBorderColorSameAsPositive: flags & 1 && flags & 8 ? 0 : undefined,
      axisPosition: AXES[axis],
    });
    // which colors there are. The first one is there if no older rule has it
    const rest = [
      flags & 1 && 'x14:borderColor',
      flags & 4 && 'x14:negativeFillColor',
      flags & 1 && flags & 8 && 'x14:negativeBorderColor',
      axis !== 2 && 'x14:axisColor',
    ].filter(Boolean);
    Object.defineProperty(bar, 'colorTags', {
      get: () => (bar.colors.length > rest.length ? ['x14:fillColor', ...rest] : rest),
    });
  }
  return bar;
};

const VALIDATIONS = [undefined, 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'];
const STYLES = [undefined, 'warning', 'information'];
const INPUT_MODES = [
  undefined,
  'on',
  'off',
  'disabled',
  'hiragana',
  'fullKatakana',
  'halfKatakana',
  'fullAlpha',
  'halfAlpha',
  'fullHangul',
  'halfHangul',
];
const LIMITS = [
  undefined,
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
];

class Validations {
  constructor(formulas, onLost) {
    Object.assign(this, {formulas, onLost, old: [], recent: []});
  }

  take(type, fields) {
    switch (type) {
      case 573:
        this.attributes = readInputs(fields);
        break;
      case 1054:
        fields.u32();
        this.newAttributes = readInputs(fields);
        break;
      // a list that is too long for a formula: it is the text of one
      case 681:
        this.list = fields.text();
        break;
      case 64:
      case 1053:
        this.read(fields, type === 1053);
        this.list = undefined;
        break;
      default:
        return false;
    }
    return true;
  }

  read(fields, isNew) {
    let own = [];
    let place;
    try {
      if (isNew) {
        const header = readHeader(fields, this.formulas);
        own = header.formulas;
        [place] = header.ranges;
      }
      const flags = fields.u32();
      if (!isNew) place = readRanges(fields);
      const [errorTitle, error, promptTitle, prompt] = [
        fields.textOrNone(),
        fields.textOrNone(),
        fields.textOrNone(),
        fields.textOrNone(),
      ];
      const {ref, anchor} = place;
      if (!isNew) {
        const next = () =>
          fields.left >= 4 && fields.view.getUint32(fields.at, true)
            ? this.formulas.read(fields, anchor)
            : (fields.left >= 4 && fields.take(Math.min(8, fields.left)), undefined);
        own = [next(), next()];
      }
      const kind = flags & 15;
      // the items are apart in another way
      if (kind === 3 && own[0]) own[0] = own[0].replace(/\0/g, ',');
      if (this.list !== undefined) own[0] = this.list;
      const attributes = {
        type: VALIDATIONS[kind],
        errorStyle: STYLES[(flags >> 4) & 7],
        imeMode: INPUT_MODES[(flags >> 10) & 0xff],
        operator: LIMITS[(flags >> 20) & 15],
        allowBlank: yes(flags & 0x100),
        showDropDown: yes(flags & 0x200),
        showInputMessage: yes(flags & 0x40000),
        showErrorMessage: yes(flags & 0x80000),
        errorTitle,
        error,
        promptTitle,
        prompt,
      };
      const formula = (text, i) => {
        if (text === undefined) return undefined;
        const tag = `formula${i + 1}`;
        return isNew
          ? `<x14:${tag}><xm:f>${encodeText(text)}</xm:f></x14:${tag}>`
          : `<${tag}>${encodeText(text)}</${tag}>`;
      };
      const inside = own.slice(0, 2).map(formula);
      if (isNew)
        this.recent.push(
          element('x14:dataValidation', attributes, inside, `<xm:sqref>${ref}</xm:sqref>`)
        );
      else this.old.push(element('dataValidation', {...attributes, sqref: ref}, inside));
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      this.onLost('validations');
    }
  }

  toXml() {
    const {old, recent} = this;
    return {
      validations:
        old.length > 0 && element('dataValidations', {count: old.length, ...this.attributes}, old),
      ext:
        recent.length > 0 &&
        `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${NEW}">${element(
          'x14:dataValidations',
          {'xmlns:xm': CELLS, count: recent.length, ...this.newAttributes},
          recent
        )}</ext>`,
    };
  }
}

const readInputs = fields => {
  const flags = fields.u16();
  const [xWindow, yWindow] = [fields.u32(), fields.u32()];
  return {
    disablePrompts: yes(flags & 1),
    xWindow: xWindow || undefined,
    yWindow: yWindow || undefined,
  };
};

const EMPTY_CELLS = ['zero', 'gap', 'span'];
const SPARKLINES = [undefined, 'column', 'stacked'];
const SPARK_COLORS = [
  'colorSeries',
  'colorNegative',
  'colorAxis',
  'colorMarkers',
  'colorFirst',
  'colorLast',
  'colorHigh',
  'colorLow',
];

// The small charts in cells. MS-XLSB 2.4.236
class Sparklines {
  constructor(formulas, onLost) {
    Object.assign(this, {formulas, onLost, groups: []});
  }

  take(type, fields) {
    const group = this.groups[this.groups.length - 1];
    try {
      if (type === 1041) this.groups.push(this.readGroup(fields));
      else if (type === 1043) {
        const {ranges, refs, formulas} = readHeader(fields, this.formulas);
        const place = ranges.length ? ranges[0].ref : refs[0];
        group.items.push(
          element(
            'x14:sparkline',
            undefined,
            formulas[0] !== undefined && `<xm:f>${encodeText(formulas[0])}</xm:f>`,
            `<xm:sqref>${place}</xm:sqref>`
          )
        );
      } else return false;
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      // the ones that come next are of this group
      if (type === 1041) this.groups.push({items: []});
      this.onLost('sparklines');
    }
    return true;
  }

  readGroup(fields) {
    const {formulas} = readHeader(fields, this.formulas);
    const flags = fields.u16();
    const bit = at => yes((flags >> at) & 1);
    const colors = SPARK_COLORS.map(tag => {
      const color = colorOf(fields);
      return color && element(`x14:${tag}`, color);
    });
    const [max, min, weight] = [fields.f64(), fields.f64(), fields.f64()];
    const kind = fields.u32();
    const axis = (isOwn, isGroup) => {
      if (isOwn) return undefined;
      return isGroup ? 'group' : 'custom';
    };
    const [maxAxisType, minAxisType] = [axis(bit(11), bit(13)), axis(bit(12), bit(14))];
    const attributes = {
      manualMax: maxAxisType === 'custom' ? max : undefined,
      manualMin: minAxisType === 'custom' ? min : undefined,
      lineWeight: weight === 0.75 ? undefined : weight,
      type: SPARKLINES[kind],
      dateAxis: bit(0),
      displayEmptyCellsAs: EMPTY_CELLS[(flags >> 1) & 3],
      markers: bit(3),
      high: bit(4),
      low: bit(5),
      first: bit(6),
      last: bit(7),
      negative: bit(8),
      displayXAxis: bit(9),
      displayHidden: bit(10),
      minAxisType,
      maxAxisType,
      rightToLeft: bit(15),
    };
    return {attributes, colors, formula: formulas[0], items: []};
  }

  toXml() {
    const list = this.groups
      .filter(({items}) => items.length)
      .map(({attributes, colors, formula, items}) =>
        element(
          'x14:sparklineGroup',
          attributes,
          colors,
          formula !== undefined && `<xm:f>${encodeText(formula)}</xm:f>`,
          element('x14:sparklines', undefined, items)
        )
      );
    return (
      list.length > 0 &&
      `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${NEW}">${element(
        'x14:sparklineGroups',
        {'xmlns:xm': CELLS},
        list
      )}</ext>`
    );
  }
}

module.exports = {
  Filters,
  Rules,
  Validations,
  Sparklines,
  readRanges,
  readHeader,
  NEW,
  CELLS,
};
