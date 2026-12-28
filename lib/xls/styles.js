// The fonts, colors and cell formats of an .xls as the styles of ExcelJS
/* eslint-disable no-bitwise */
const {parse, builtIn} = require('./formats');
const {markFileStyle, NAMED} = require('../doc/cell');
const {setOrigin} = require('../xlsx/keep/styles');

// the colors 8 to 63 of a file that does not have its own
const PALETTE = `
  000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080
  C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF
  800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC
  99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333
`
  .trim()
  .split(/\s+/);

// A look finds the number formats of the program by other numbers than a cell: these are the numbers of
// a cell. MS-XLS does not say so, but the files of Excel do, and an .xlsx has the same in its `dxf`s
const FORMATS = [
  ...[0, 1, 2, 3, 4, 37, 38, 39, 40, 5, 6, 7, 8, 9, 10, 11, 48, 12],
  ...[13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 47, 49, 46, 42, 41, 44, 43],
];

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

// the styles that every workbook has. The names of those of Excel 2007 are in the file
const NAMES = [
  'Normal',
  'RowLevel_',
  'ColLevel_',
  'Comma',
  'Currency',
  'Percent',
  'Comma [0]',
  'Currency [0]',
  'Hyperlink',
  'Followed Hyperlink',
];
// in the order of their bits
const PARTS = ['numFmt', 'font', 'alignment', 'border', 'fill', 'protection'];

const rotationOf = rotation => {
  if (rotation === 255) return 'vertical';
  if (!rotation || rotation > 180) return undefined;
  return rotation > 90 ? 90 - rotation : rotation;
};

class Styles {
  constructor({fonts, formats, styles, styleNames = [], looks = [], palette, country}) {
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
    this.looks = new Map(looks);
    this.models = [];
    this.parsed = new Map();
    // the styles with a name, by the place of their looks
    this.named = new Map();
    this.fileStyles = this._readNames(styleNames);
  }

  // {xfs, names} as those of an .xlsx, or undefined. See StylesXform.fileStyles
  _readNames(list) {
    const isStyle = format => !!this.styles[format] && (this.styles[format][2] & 4) !== 0;
    const used = new Set(this.styles.filter(([, , flags]) => !(flags & 4)).map(([, , flags]) => flags >> 4));
    // the cells without a style have the first one, and its looks are as for every .xls
    const xfs = [{parts: {}}];
    const names = [];
    const known = new Set();
    list.forEach(([format, own, text, flags]) => {
      const [builtinId, level] = own || [];
      const isLevel = builtinId === 1 || builtinId === 2;
      const name = text || (NAMES[builtinId] || '') + (isLevel ? (level % 7) + 1 : '');
      if (!isStyle(format) || !name || known.has(name.toLowerCase())) return;
      // Excel 2007 writes all of its own ones, and has them without the file
      const isOfExcel = flags !== null && (flags & 1) && !(flags & 4);
      if (isOfExcel && builtinId > 0 && !used.has(format)) return;
      known.add(name.toLowerCase());
      if (builtinId !== 0 && !this.named.has(format)) {
        const parts = {...this.get(format + 1).style};
        const bits = this.styles[format][25];
        const apply = {};
        // here a part that is on does not count
        PARTS.forEach((part, i) => (apply[part] = bits & (1 << i) ? '0' : undefined));
        const xf = {parts, apply};
        this.named.set(format, {xf, id: xfs.push(xf) - 1});
      }
      names.push({
        name,
        xfId: builtinId === 0 ? 0 : this.named.get(format).id,
        builtinId,
        iLevel: isLevel ? level % 7 : undefined,
        hidden: flags & 2 ? 1 : undefined,
        customBuiltin: own && flags & 4 ? 1 : undefined,
      });
    });
    return names.length ? {xfs, names} : undefined;
  }

  // Says of a cell which style it has, and what it has of its own
  _setName(style, numbers) {
    const named = !(numbers[2] & 4) && this.named.get(numbers[2] >> 4);
    if (!named) return;
    const {xf} = named;
    const apply = {};
    PARTS.forEach((part, i) => {
      // some programs do not say it
      const isOwn = numbers[25] & (1 << i) || JSON.stringify(style[part]) !== JSON.stringify(xf.parts[part]);
      apply[part] = isOwn ? '1' : undefined;
    });
    style[NAMED] = {xf, apply, parts: {...style}};
  }

  // 0 to 7 are the first eight of the palette, which nobody can change. The others are the text and
  // the background of the window
  color(index) {
    if (index < 8) return {argb: `FF${PALETTE[index]}`};
    const argb = this.palette[index - 8];
    return argb && {argb};
  }

  // after the palette come the text and the background of the window, and far away what Excel picks
  numbered(index) {
    return this.color(index) || (index < 66 ? {indexed: index} : {auto: true});
  }

  // The place of a color in the list of an .xlsx, which is that of a file without own colors. If it is
  // not there, that of the one that is most like it
  indexOf(argb) {
    const partsOf = hex => [0, 2, 4].map(at => parseInt(hex.substr(at, 2), 16));
    const own = partsOf(argb.slice(2));
    const distances = PALETTE.map(hex => partsOf(hex).reduce((sum, part, i) => sum + ((part - own[i]) ** 2), 0));
    return distances.indexOf(Math.min(...distances)) + 8;
  }

  // If that list has the color itself
  isUsual(argb) {
    return PALETTE.includes(argb.slice(2));
  }

  // a color of Excel 2007: 1 is one of the palette, 2 has its red, green and blue, and 3 is of the theme
  fullColor(kind, value, tint) {
    let color;
    if (kind === 1) color = this.numbered(value);
    if (kind === 2) {
      const hex = [value, value >> 8, value >> 16].map(byte => (byte & 255).toString(16).padStart(2, '0'));
      color = {argb: `FF${hex.join('').toUpperCase()}`};
    }
    if (kind === 3) color = {theme: value};
    if (color && tint) color.tint = tint;
    return color;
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
    // some programs put here the byte of Windows, which has the family in its other half
    const kind = family > 5 ? family >> 4 : family;
    if (kind && kind <= 5) font.family = kind;
    if (charset) font.charset = charset;
    return font;
  }

  // there is no font 4
  font(index) {
    return this.fonts[index > 4 ? index - 1 : index];
  }

  // the one of the first style, `Normal`, with its exact color
  get defaultFont() {
    const normal = this.get(1);
    return (normal && normal.style.font) || this.font(0);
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
    if (!model && this.styles[id - 1]) {
      model = this.models[id] = this.modelOf(this.styles[id - 1]);
      const look = this.looks.get(id - 1);
      if (look) this.extend(model.style, Buffer.from(look, 'hex'));
      this._setName(model.style, this.styles[id - 1]);
    }
    return model;
  }

  // A style that only has what it changes, for a conditional format. MS-XLS 2.5.92. After it may come
  // the colors of Excel 2007
  differential(bytes) {
    const style = {};
    // the sides whose line it takes away, and whether it puts small letters back in their place
    const noLines = {};
    let isPlain = false;
    if (bytes.length < 6) return style;
    const flags = bytes.readUInt32LE(0);
    const has = bit => (flags & (2 ** bit)) !== 0;
    let at = 6;
    // null if it is cut
    const take = size => {
      at += size;
      return at <= bytes.length ? bytes.subarray(at - size, at) : null;
    };
    // a bit that is on says that the rule does not change this
    const changes = bit => !has(bit);

    if (has(25)) {
      const isOwn = bytes[4] & 1;
      const part = take(2);
      if (!part) return style;
      let numFmt;
      if (isOwn) {
        const size = part.readUInt16LE(0);
        const text = take(Math.max(size - 2, 0));
        if (!text || text.length < 3) return style;
        numFmt = text[2] & 1 ? text.toString('utf16le', 3) : text.toString('latin1', 3);
        ({numFmt} = parse(numFmt));
      } else {
        const id = FORMATS[part[1]];
        ({numFmt} = this.formatOf(id === undefined ? part[1] : id));
      }
      if (changes(19)) style.numFmt = numFmt;
    }
    if (has(26)) {
      const part = take(118);
      if (!part) return style;
      const font = {};
      const count = part[0];
      const isWide = part[1] & 1;
      const end = Math.min(2 + (isWide ? count * 2 : count), 64);
      if (count) font.name = part.toString(isWide ? 'utf16le' : 'latin1', 2, end);
      const height = part.readInt32LE(64);
      if (height > 0) font.size = height / 20;
      const options = part.readUInt32LE(68);
      const same = part.readUInt32LE(88);
      if (!(same & 2)) font.italic = !!(options & 2);
      if (!(same & 128)) font.strike = !!(options & 128);
      if (!part.readUInt32LE(100)) font.bold = part.readUInt16LE(72) >= 600;
      if (!part.readUInt32LE(92)) {
        const position = part.readUInt16LE(74);
        isPlain = !position;
        font.vertAlign = [undefined, 'superscript', 'subscript'][position];
      }
      if (!part.readUInt32LE(96)) font.underline = UNDERLINES[part[76]] || 'none';
      const color = part.readInt32LE(80);
      if (color >= 0) font.color = this.numbered(color);
      Object.keys(font).forEach(name => font[name] === undefined && delete font[name]);
      if (Object.keys(font).length) style.font = font;
    }
    if (has(27)) {
      const part = take(8);
      if (!part) return style;
      const align = part.readUInt32LE(0);
      const alignment = {};
      if (changes(0) && HORIZONTAL[align & 7]) alignment.horizontal = HORIZONTAL[align & 7];
      if (changes(1) && VERTICAL[(align >> 4) & 7]) alignment.vertical = VERTICAL[(align >> 4) & 7];
      if (changes(2)) alignment.wrapText = !!(align & 8);
      if (changes(3)) alignment.textRotation = rotationOf((align >> 8) & 255) || 0;
      if (changes(4) && align & 128) alignment.justifyLastLine = true;
      if (changes(5) && (align >> 16) & 15) alignment.indent = (align >> 16) & 15;
      if (changes(6)) alignment.shrinkToFit = !!(align & 0x100000);
      if (Object.keys(alignment).length) style.alignment = alignment;
    }
    if (has(28)) {
      const part = take(8);
      if (!part) return style;
      const [one, two] = [part.readUInt32LE(0), part.readUInt32LE(4)];
      const border = {};
      [
        ['left', 10, one & 15, (one >> 16) & 127],
        ['right', 11, (one >> 4) & 15, (one >> 23) & 127],
        ['top', 12, (one >> 8) & 15, two & 127],
        ['bottom', 13, (one >> 12) & 15, (two >> 7) & 127],
      ].forEach(([side, bit, line, color]) => {
        if (changes(bit) && !line) noLines[side] = {};
        if (changes(bit) && LINES[line]) border[side] = {style: LINES[line], color: this.color(color) || {indexed: 64}};
      });
      if (Object.keys(border).length) style.border = border;
    }
    if (has(29)) {
      const part = take(4);
      if (!part) return style;
      const bits = part.readUInt32LE(0);
      const pattern = changes(16) ? PATTERNS[(bits >> 10) & 63] : 'solid';
      // a color here is what comes over the cell, and that is the one of the background
      const fill = {type: 'pattern', pattern: pattern || 'solid'};
      if (changes(17)) fill.fgColor = this.color((bits >> 16) & 127) || {indexed: (bits >> 16) & 127};
      if (changes(18)) fill.bgColor = this.color((bits >> 23) & 127) || {indexed: (bits >> 23) & 127};
      style.fill = fill;
    }
    if (has(30)) {
      const part = take(2);
      if (!part) return style;
      style.protection = {locked: !!(part[0] & 1), hidden: !!(part[0] & 2)};
    }
    if (bytes.length >= at + 8) this.extend(style, bytes.subarray(at));
    const exact = {...style, isExact: true};
    if (isPlain) exact.font = {...style.font, vertAlign: 'baseline'};
    if (style.border || Object.keys(noLines).length) exact.border = {...style.border, ...noLines};
    setOrigin(style, {exact});
    return style;
  }

  // the exact colors: a number that says what it is, a size, and then the kind and the color
  extend(style, bytes) {
    const COLORS = {
      4: color => style.fill && (style.fill.fgColor = color),
      5: color => style.fill && (style.fill.bgColor = color),
      7: color => style.border && style.border.top && (style.border.top.color = color),
      8: color => style.border && style.border.bottom && (style.border.bottom.color = color),
      9: color => style.border && style.border.left && (style.border.left.color = color),
      10: color => style.border && style.border.right && (style.border.right.color = color),
      11: color => style.border && style.border.diagonal && (style.border.diagonal.color = color),
      13: color => (style.font = {...style.font, color}),
    };
    const SCHEMES = {1: 'major', 2: 'minor'};
    const count = bytes.readUInt16LE(6);
    let at = 8;
    for (let i = 0; i < count && at + 4 <= bytes.length; i++) {
      const [what, size] = [bytes.readUInt16LE(at), bytes.readUInt16LE(at + 2)];
      if (COLORS[what] && size >= 12 && at + 12 <= bytes.length) {
        const tint = Math.round((bytes.readInt16LE(at + 6) / 32767) * 1e6) / 1e6;
        const color = this.fullColor(bytes.readUInt16LE(at + 4), bytes.readUInt32LE(at + 8), tint);
        if (color) COLORS[what](color);
      }
      const isWord = size >= 6 && at + 6 <= bytes.length;
      const word = isWord ? bytes.readUInt16LE(at + 4) : 0;
      if (what === 6) style.fill = this.gradientOf(bytes.subarray(at + 4, at + size)) || style.fill;
      if (what === 14 && SCHEMES[word]) style.font = {...style.font, scheme: SCHEMES[word]};
      // the old place for it has only four bits
      if (what === 15 && word <= 250) style.alignment = {...style.alignment, indent: word};
      at += Math.max(size, 4);
    }
  }

  // from one color to another. MS-XLS 2.5.280
  gradientOf(bytes) {
    if (bytes.length < 48) return undefined;
    const [degree, left, , top] = [4, 12, 20, 28].map(at => bytes.readDoubleLE(at));
    const stops = [];
    for (let i = 0, at = 48; i < bytes.readUInt32LE(44) && at + 22 <= bytes.length; i++, at += 22) {
      const color = this.fullColor(bytes.readUInt16LE(at), bytes.readUInt32LE(at + 2), bytes.readDoubleLE(at + 14));
      const position = bytes.readDoubleLE(at + 6);
      if (color && position >= 0 && position <= 1) stops.push({position, color});
    }
    if (stops.length < 2) return undefined;
    if (bytes.readUInt32LE(0) === 0) return {type: 'gradient', gradient: 'angle', degree: degree || 0, stops};
    return {type: 'gradient', gradient: 'path', center: {left: left || 0, top: top || 0}, stops};
  }

  modelOf(numbers) {
    const [font, format, flags, horizontal, wrap, vertical, rotation, indent, shrink, order] = numbers;
    const [left, right, top, bottom, diagonal, ...colors] = numbers.slice(10, 20);
    const [diagonals, pattern, front, back, justify, , button] = numbers.slice(20);
    const style = markFileStyle({});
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
    if (justify) alignment.justifyLastLine = true;
    if (rotationOf(rotation)) alignment.textRotation = rotationOf(rotation);
    if (order) alignment.readingOrder = order === 2 ? 'rtl' : 'ltr';
    if (Object.keys(alignment).length) style.alignment = alignment;

    if (!(flags & 1) || flags & 2) style.protection = {locked: !!(flags & 1), hidden: !!(flags & 2)};
    if (flags & 8) style.quotePrefix = true;
    if (button) style.pivotButton = true;
    return {style, isDate};
  }
}

Styles.PATTERNS = PATTERNS;
module.exports = Styles;
