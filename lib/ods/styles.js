// The styles of an .ods as those of the cells here
const {childrenOf, childOf, find} = require('./xml');
const {codeOf} = require('./formats');
const {toPoints, round, isTrue} = require('./units');

const DATA_STYLES = ['number', 'currency', 'percentage', 'date', 'time', 'boolean', 'text'].map(
  kind => `number:${kind}-style`
);
const NUMBERS = [
  ['number:date-style', 'dd/mm/yyyy'],
  ['number:time-style', 'hh:mm:ss'],
];

const colorOf = value =>
  /^#[0-9a-f]{6}$/i.test(value || '') ? {argb: `FF${value.slice(1).toUpperCase()}`} : undefined;
const isNone = value => !value || value === 'none';
const isEmpty = object => !Object.keys(object).length;

// 'Liberation Sans', serif
const familyOf = value =>
  (value || '')
    .split(',')[0]
    .trim()
    .replace(/^(['"])(.*)\1$/, '$2');

const underlineOf = attributes => {
  const isDouble = attributes['style:text-underline-type'] === 'double';
  if (isNone(attributes['style:text-underline-style'])) return undefined;
  return isDouble ? 'double' : true;
};

const verticalOf = (position = '') => {
  if (/^(?:super|[1-9])/.test(position.trim())) return 'superscript';
  return /^(?:sub|-)/.test(position.trim()) ? 'subscript' : undefined;
};

// Only what `attributes` says
const fontOf = (attributes, faces) => {
  const font = {};
  const face = attributes['style:font-name'];
  const name =
    (face !== undefined && faces.get(face)) || familyOf(attributes['fo:font-family']) || face;
  const size = toPoints(attributes['fo:font-size']);
  const weight = attributes['fo:font-weight'];
  const color = isTrue(attributes['style:use-window-font-color'])
    ? undefined
    : colorOf(attributes['fo:color']);
  const underline = underlineOf(attributes);
  const lines = ['style:text-line-through-style', 'style:text-line-through-type'].map(
    key => attributes[key]
  );
  const vertAlign = verticalOf(attributes['style:text-position']);
  if (weight === 'bold' || weight >= 600) font.bold = true;
  if (['italic', 'oblique'].includes(attributes['fo:font-style'])) font.italic = true;
  if (underline) font.underline = underline;
  if (lines.some(line => !isNone(line)) && !lines.includes('none')) font.strike = true;
  if (isTrue(attributes['style:text-outline'])) font.outline = true;
  if (!isNone(attributes['fo:text-shadow'])) font.shadow = true;
  if (vertAlign) font.vertAlign = vertAlign;
  if (size) font.size = round(size, 1);
  if (color) font.color = color;
  if (name) font.name = name;
  return font;
};

const fillOf = (attributes, isRule) => {
  const color = colorOf(attributes['fo:background-color']);
  if (!color) return undefined;
  // the fill of a rule has its color in the other one
  return {type: 'pattern', pattern: 'solid', [isRule ? 'bgColor' : 'fgColor']: color};
};

// the widths of a solid line, in points
const WIDTHS = [
  [0.5, 'hair'],
  [1.3, 'thin'],
  [2.2, 'medium'],
  [Infinity, 'thick'],
];
// a line of an .ods, like 0.74pt solid #000000
const LINES = {
  double: 'double',
  'double-thin': 'double',
  dotted: 'dotted',
  'dash-dot': 'dashDot',
  'dash-dot-dot': 'dashDotDot',
};
const MEDIUM = {
  dashed: 'mediumDashed',
  'fine-dashed': 'mediumDashed',
  'dash-dot': 'mediumDashDot',
  'dash-dot-dot': 'mediumDashDotDot',
};
const NAMED = {thin: 0.75, medium: 1.75, thick: 2.5};
const lineOf = value => {
  if (isNone(value) || /\b(?:none|hidden)\b/.test(value)) return undefined;
  const words = value.trim().split(/\s+/);
  const color = colorOf(words.find(word => word[0] === '#'));
  const length = words.find(word => /^[\d.]/.test(word) || NAMED[word]);
  const width = NAMED[length] || toPoints(length) || 0;
  const line = words.find(word => /^[a-z]/.test(word) && !NAMED[word]) || 'solid';
  if (!width) return undefined;
  let style = LINES[line];
  if (width >= 1.5 && MEDIUM[line]) style = MEDIUM[line];
  else if (line === 'dashed') style = 'dashed';
  else if (line === 'fine-dashed') style = 'dashed';
  else if (!style) [, style] = WIDTHS.find(([most]) => width < most);
  return color ? {style, color} : {style};
};

const borderOf = attributes => {
  const border = {};
  ['top', 'left', 'bottom', 'right'].forEach(side => {
    const own = attributes[`fo:border-${side}`];
    const line = lineOf(own === undefined ? attributes['fo:border'] : own);
    if (line) border[side] = line;
  });
  const [up, down] = [
    lineOf(attributes['style:diagonal-bl-tr']),
    lineOf(attributes['style:diagonal-tl-br']),
  ];
  if (up || down) border.diagonal = {...(up || down), up: !!up, down: !!down};
  return isEmpty(border) ? undefined : border;
};

const HORIZONTAL = {
  start: 'left',
  left: 'left',
  center: 'center',
  end: 'right',
  right: 'right',
  justify: 'justify',
};
// a step of the indent, in points
const INDENT = 10;
const alignmentOf = (cell, paragraph) => {
  const alignment = {};
  const isFix = cell['style:text-align-source'] !== 'value-type';
  const horizontal = isTrue(cell['style:repeat-content'])
    ? 'fill'
    : isFix && HORIZONTAL[paragraph['fo:text-align']];
  const isSpread = ['css3t:text-justify', 'style:text-justify'].some(
    key => paragraph[key] === 'distribute'
  );
  if (horizontal) alignment.horizontal = isSpread ? 'distributed' : horizontal;
  const vertical = {top: 'top', middle: 'middle', bottom: 'bottom'}[cell['style:vertical-align']];
  if (vertical && vertical !== 'bottom') alignment.vertical = vertical;
  if (cell['loext:vertical-justify'] === 'distribute') alignment.vertical = 'distributed';
  else if (cell['style:vertical-align'] === 'justify') alignment.vertical = 'justify';
  if (cell['fo:wrap-option'] === 'wrap') alignment.wrapText = true;
  if (isTrue(cell['style:shrink-to-fit'])) alignment.shrinkToFit = true;
  const indent = Math.round((toPoints(paragraph['fo:margin-left']) || 0) / INDENT);
  if (indent > 0 && ['left', 'right', 'distributed'].includes(alignment.horizontal))
    alignment.indent = Math.min(indent, 250);
  const angle = ((Math.round(parseFloat(cell['style:rotation-angle']) || 0) % 360) + 360) % 360;
  if (cell['style:direction'] === 'ttb') alignment.textRotation = 'vertical';
  else if (angle && angle <= 90) alignment.textRotation = angle;
  else if (angle >= 270) alignment.textRotation = angle - 360;
  const mode = paragraph['style:writing-mode'];
  if (mode === 'rl-tb') alignment.readingOrder = 'rtl';
  else if (mode === 'lr-tb') alignment.readingOrder = 'ltr';
  return isEmpty(alignment) ? undefined : alignment;
};

const protectionOf = value => {
  if (!value || value === 'protected') return undefined;
  const isHidden = /hidden/.test(value);
  const isLocked = /protected/.test(value);
  return {locked: isLocked, hidden: isHidden};
};

const PROPERTIES = [
  'style:table-cell-properties',
  'style:text-properties',
  'style:paragraph-properties',
];

// `parts` are the trees of the content and of the styles
class Styles {
  constructor({content, styles}) {
    // the names of one part are only of it, but those with a name that people see are of all
    this.roots = [find(content, 'office:document-content'), find(styles, 'office:document-styles')];
    this.lists = this.roots.map((root, i) => {
      const own = new Map();
      const add = list => {
        ((list && list.children) || []).forEach(item => {
          if (!item.attributes) return;
          const {'style:name': name, 'style:family': family} = item.attributes;
          const key =
            item.name === 'style:style' ? `${family} ${name}` : `${this._kindOf(item)} ${name}`;
          if (name !== undefined && !own.has(key)) own.set(key, item);
        });
      };
      add(childOf(root, 'office:automatic-styles'));
      if (i) add(childOf(root, 'office:styles'));
      return own;
    });
    this.faces = new Map();
    this.roots.forEach(root => {
      childrenOf(childOf(root, 'office:font-face-decls'), 'style:font-face').forEach(
        ({attributes}) => {
          const family = familyOf(attributes['svg:font-family']);
          if (family && !this.faces.has(attributes['style:name']))
            this.faces.set(attributes['style:name'], family);
        }
      );
    });
    this.usual = new Map();
    childrenOf(find(this.roots[1], 'office:styles'), 'style:default-style').forEach(item => {
      this.usual.set(item.attributes['style:family'], item);
    });
    this.cells = new Map();
    this.merged = new Map();
    const base = this._mergedOf('Default', 'table-cell');
    this.base = base.properties;
    this.baseFont = {size: 10, ...fontOf(this.base[PROPERTIES[1]], this.faces)};
  }

  // The headers are in the part of the styles, and say only the names that are there
  forPages() {
    const own = Object.create(this);
    return Object.assign(own, {lists: [new Map(), this.lists[1]], merged: new Map()});
  }

  _kindOf({name}) {
    return DATA_STYLES.includes(name) ? 'number' : name;
  }

  // An item with a name, first in the content
  find(kind, name) {
    const item = this.lists.map(list => list.get(`${kind} ${name}`)).find(Boolean);
    if (item || name === undefined) return item;
    // some elements say the name that people see
    if (!this.shown) {
      this.shown = new Map();
      this.lists[1].forEach((other, key) => {
        const shown = other.attributes['style:display-name'];
        if (shown !== undefined)
          this.shown.set(`${key.slice(0, key.indexOf(' '))} ${shown}`, other);
      });
    }
    return this.shown.get(`${kind} ${name}`);
  }

  // {properties, format}: what a style, and all that it comes from, say
  _mergedOf(name, family) {
    const key = `${family} ${name}`;
    if (this.merged.has(key)) return this.merged.get(key);
    const chain = [];
    let item = this.find(family, name);
    while (item && !chain.includes(item) && chain.length < 100) {
      chain.unshift(item);
      item = this.find(family, item.attributes['style:parent-style-name']);
    }
    const usual = this.usual.get(family);
    if (usual) chain.unshift(usual);
    const properties = Object.fromEntries(PROPERTIES.map(tag => [tag, {}]));
    let format;
    chain.forEach(({attributes, children}) => {
      if (attributes['style:data-style-name']) format = attributes['style:data-style-name'];
      children.forEach(child => {
        if (properties[child.name]) this._add(properties[child.name], child.attributes);
      });
    });
    const merged = {properties, format, isKnown: chain.length > (usual ? 1 : 0)};
    this.merged.set(key, merged);
    return merged;
  }

  _add(all, attributes) {
    // a line for all sides takes the place of those before
    if (attributes['fo:border'] !== undefined) {
      ['top', 'left', 'bottom', 'right'].forEach(side => delete all[`fo:border-${side}`]);
    }
    if (attributes['fo:color'] !== undefined) delete all['style:use-window-font-color'];
    if (attributes['fo:font-family'] !== undefined) delete all['style:font-name'];
    Object.assign(all, attributes);
  }

  // {code, kind} of a format of numbers
  formatOf(name) {
    if (name === undefined) return undefined;
    if (!this.formats) this.formats = new Map();
    if (!this.formats.has(name)) {
      const item = this.find('number', name);
      const list =
        item && (this.lists[0].get(`number ${name}`) === item ? this.lists : [this.lists[1]]);
      const other = own => list.map(all => all.get(`number ${own}`)).find(Boolean);
      const code = item && codeOf(item, other);
      this.formats.set(
        name,
        item && {code: code && code !== 'General' ? code : undefined, kind: item.name}
      );
    }
    return this.formats.get(name);
  }

  // The style of the cells with this one: {style, maps}. All of them share it
  cellOf(name) {
    let cell = this.cells.get(name);
    if (cell) return cell;
    const {properties, format} = this._mergedOf(
      name === undefined ? 'Default' : name,
      'table-cell'
    );
    const [own, text, paragraph] = PROPERTIES.map(tag => properties[tag]);
    const style = {};
    const {code, kind} = this.formatOf(format) || {};
    if (code) style.numFmt = code;
    const font = {size: 10, ...fontOf(text, this.faces)};
    if (JSON.stringify(sorted(font)) !== JSON.stringify(sorted(this.baseFont)))
      style.font = this.completeFont(font);
    const parts = {
      fill: fillOf(own),
      border: borderOf(own),
      alignment: alignmentOf(own, paragraph),
      protection: protectionOf(own['style:cell-protect']),
    };
    Object.keys(parts).forEach(key => {
      if (parts[key]) style[key] = parts[key];
    });
    const item = this.find('table-cell', name);
    cell = {
      style,
      isPlain: isEmpty(style),
      kind,
      maps: item ? childrenOf(item, 'style:map') : [],
      text,
    };
    this.cells.set(name, cell);
    return cell;
  }

  completeFont(font) {
    return font.name ? font : {...font, name: this.baseFont.name || 'Liberation Sans'};
  }

  // the font of a piece of a text in a cell. Undefined for one that is like the cell
  spanOf(name, cell) {
    const {properties, isKnown} = this._mergedOf(name, 'text');
    const text = properties[PROPERTIES[1]];
    if (!isKnown || isEmpty(text)) return undefined;
    const all = {...cell.text};
    this._add(all, text);
    return this.completeFont({size: 10, ...fontOf(all, this.faces)});
  }

  // the style of a rule has only what is not as usual
  ruleOf(name) {
    const {properties, format} = this._mergedOf(name, 'table-cell');
    const [own, text, paragraph] = PROPERTIES.map(tag => {
      const {[tag]: all} = properties;
      return Object.fromEntries(
        Object.entries(all).filter(([key, value]) => this.base[tag][key] !== value)
      );
    });
    const style = {};
    const {code} = this.formatOf(format) || {};
    const parts = {
      numFmt: code,
      font: fontOf(text, this.faces),
      fill: fillOf(own, true),
      border: borderOf(own),
      alignment: alignmentOf(own, paragraph),
      protection: protectionOf(own['style:cell-protect']),
    };
    // Excel does not change these with a rule
    delete parts.font.name;
    delete parts.font.size;
    Object.keys(parts).forEach(key => {
      if (parts[key] && !isEmpty(parts[key])) style[key] = parts[key];
    });
    return style;
  }

  // the attributes of an element inside a style
  propertiesOf(family, name, tag) {
    const item = this.find(family, name);
    return (item && (childOf(item, tag) || {}).attributes) || {};
  }

  // the format of a value whose style has none
  static usualFormat(kind) {
    return NUMBERS.find(([name]) => name === `number:${kind}-style`)[1];
  }
}

const sorted = object =>
  Object.fromEntries(Object.entries(object).sort(([a], [b]) => (a < b ? -1 : 1)));

module.exports = {Styles, colorOf, fontOf, familyOf};
