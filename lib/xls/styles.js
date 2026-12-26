// The fonts, colors and cell formats of an .xls as the styles of ExcelJS
/* eslint-disable no-bitwise */
const {parse, builtIn} = require('./formats');
const {FileStyle} = require('../doc/cell');

// the colors 8 to 63 of a file that does not have its own
const PALETTE = `
  000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080
  C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF
  800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC
  99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333
`
  .trim()
  .split(/\s+/);

const LINES = [
  undefined,
  'thin',
  'medium',
  'dashed',
  'dotted',
  'thick',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
];
const PATTERNS = [
  'none',
  'solid',
  'mediumGray',
  'darkGray',
  'lightGray',
  'darkHorizontal',
  'darkVertical',
  'darkDown',
  'darkUp',
  'darkGrid',
  'darkTrellis',
  'lightHorizontal',
  'lightVertical',
  'lightDown',
  'lightUp',
  'lightGrid',
  'lightTrellis',
  'gray125',
  'gray0625',
];
const HORIZONTAL = [undefined, 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'];
const VERTICAL = ['top', 'middle', undefined, 'justify', 'distributed'];
const UNDERLINES = {1: true, 2: 'double', 33: 'singleAccounting', 34: 'doubleAccounting'};

class Styles {
  constructor({fonts, formats, styles, palette, country}) {
    // red is the first byte
    this.palette = PALETTE.map((color, i) => {
      const own = palette && palette[i];
      if (own === undefined) return `FF${color}`;
      const hex = [own, own >> 8, own >> 16].map(byte => (byte & 255).toString(16).padStart(2, '0'));
      return `FF${hex.join('').toUpperCase()}`;
    });
    this.fonts = fonts.map(font => this.fontOf(font));
    this.formats = new Map(formats);
    this.country = country;
    this.styles = styles;
    this.models = [];
    this.parsed = new Map();
  }

  // 0 to 7 are the first eight of the palette, which nobody can change. The others are the text and
  // the background of the window
  color(index) {
    if (index < 8) return {argb: `FF${PALETTE[index]}`};
    const argb = this.palette[index - 8];
    return argb && {argb};
  }

  fontOf([name, height, flags, color, weight, position, underline, family, charset]) {
    const font = {name, size: height / 20};
    if (weight >= 600) font.bold = true;
    if (flags & 2) font.italic = true;
    if (UNDERLINES[underline]) font.underline = UNDERLINES[underline];
    if (flags & 8) font.strike = true;
    if (flags & 16) font.outline = true;
    if (flags & 32) font.shadow = true;
    if (position === 1) font.vertAlign = 'superscript';
    if (position === 2) font.vertAlign = 'subscript';
    font.color = this.color(color);
    if (!font.color) delete font.color;
    if (family) font.family = family;
    if (charset) font.charset = charset;
    return font;
  }

  // there is no font 4
  font(index) {
    return this.fonts[index > 4 ? index - 1 : index];
  }

  formatOf(id) {
    let format = this.parsed.get(id);
    if (!format) {
      const own = this.formats.get(id);
      format = parse(own === undefined ? builtIn(id, this.country) : own);
      this.parsed.set(id, format);
    }
    return format;
  }

  // {style, isDate}. The numbers of the styles start with 1 here: for ExcelJS zero is no style
  get(id) {
    let model = this.models[id];
    if (!model && this.styles[id - 1]) model = this.models[id] = this.modelOf(this.styles[id - 1]);
    return model;
  }

  modelOf(numbers) {
    const [font, format, flags, horizontal, wrap, vertical, rotation, indent, shrink, order] = numbers;
    const [left, right, top, bottom, diagonal, ...colors] = numbers.slice(10, 20);
    const [diagonals, pattern, front, back] = numbers.slice(20);
    const style = new FileStyle();
    const {numFmt, isDate} = this.formatOf(format);
    if (numFmt !== 'General') style.numFmt = numFmt;
    if (this.font(font)) style.font = this.font(font);

    const border = {};
    [
      ['left', left],
      ['right', right],
      ['top', top],
      ['bottom', bottom],
      ['diagonal', diagonal],
    ].forEach(([side, line], i) => {
      if (!LINES[line]) return;
      border[side] = {style: LINES[line], color: this.color(colors[i]) || {indexed: 64}};
      if (side === 'diagonal') Object.assign(border[side], {up: !!(diagonals & 2), down: !!(diagonals & 1)});
    });
    if (Object.keys(border).length) style.border = border;

    if (pattern && PATTERNS[pattern]) {
      style.fill = {
        type: 'pattern',
        pattern: PATTERNS[pattern],
        fgColor: this.color(front) || {indexed: 64},
        bgColor: this.color(back) || {indexed: 65},
      };
    }

    const alignment = {};
    if (HORIZONTAL[horizontal]) alignment.horizontal = HORIZONTAL[horizontal];
    if (VERTICAL[vertical]) alignment.vertical = VERTICAL[vertical];
    if (wrap) alignment.wrapText = true;
    if (shrink) alignment.shrinkToFit = true;
    if (indent) alignment.indent = indent;
    if (rotation === 255) alignment.textRotation = 'vertical';
    else if (rotation && rotation <= 180) alignment.textRotation = rotation > 90 ? 90 - rotation : rotation;
    if (order) alignment.readingOrder = order === 2 ? 'rtl' : 'ltr';
    if (Object.keys(alignment).length) style.alignment = alignment;

    if (!(flags & 1) || flags & 2) style.protection = {locked: !!(flags & 1), hidden: !!(flags & 2)};
    return {style, isDate};
  }
}

module.exports = Styles;
