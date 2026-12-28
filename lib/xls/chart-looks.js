// The lines, areas and texts of a chart of an .xls, as the XML of an .xlsx.
//
// Excel 2007 and later write each of them twice: in a record of Excel 97, and as the XML of the
// .xlsx. An older program that changes the first does not know the second, so there is a checksum of
// the first next to the XML. With the right one the XML is what the user sees. MS-XLS 2.4.258, 2.4.325
/* eslint-disable no-bitwise, no-mixed-operators, max-classes-per-file */
const {SaxParser} = require('../utils/sax');
const utils = require('../utils/utils');
const {element} = require('./xml');

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';

const KINDS = {
  line: 0x1007,
  marker: 0x1009,
  area: 0x100a,
  crtLine: 0x101c,
  axisLine: 0x1021,
  gel: 0x1066,
  picture: 0x103c,
  shapeXml: 0x08a4,
  textXml: 0x08a5,
  richXml: 0x08a6,
  additions: 0x089e,
  moreAdditions: 0x089f,
};

// [how long a value in the list of additions is, how to read it], by its type. MS-XLS 2.5.302 to 2.5.340
const ADDITIONS = {
  0: [4, () => undefined],
  1: [4, () => undefined],
  2: [6, (bytes, at) => bytes[at + 4]],
  3: [16, (bytes, at) => bytes.readDoubleLE(at + 8)],
  4: [8, (bytes, at) => bytes.readInt32LE(at + 4)],
  5: [8, (bytes, at) => bytes.toString('utf16le', at + 8, at + 8 + bytes.readUInt32LE(at + 4) * 2), 2],
  6: [6, (bytes, at) => bytes.readUInt16LE(at + 4)],
  7: [8, (bytes, at) => ({blob: bytes.subarray(at + 8, at + 8 + bytes.readUInt32LE(at + 4))}), 1],
};

const NONE = [];

// A record: [kind, "bytes", extra, children]. What is after its end is zero, for the records of
// Excel 5.0 are shorter
class Record {
  constructor([kind, bytes, extra, children]) {
    this.kind = kind;
    this.bytes = Buffer.from(bytes, 'hex');
    this.extra = extra;
    this.children = (children || []).map(child => new Record(child));
  }

  _read(name, size, at) {
    return at + size <= this.bytes.length ? this.bytes[name](at) : 0;
  }

  u8(at) {
    return this._read('readUInt8', 1, at);
  }

  u16(at) {
    return this._read('readUInt16LE', 2, at);
  }

  i16(at) {
    return this._read('readInt16LE', 2, at);
  }

  u32(at) {
    return this._read('readUInt32LE', 4, at);
  }

  f64(at) {
    const value = this._read('readDoubleLE', 8, at);
    return Number.isFinite(value) ? value : 0;
  }

  // What Excel 2007 knows about it and Excel 97 did not: numbers and texts by their name
  get additions() {
    if (!this.found) {
      this.found = new Map();
      this.children.forEach(({kind, bytes}, i) => {
        if (kind !== KINDS.additions) return;
        const parts = [bytes.subarray(16)];
        for (let k = i + 1; (this.children[k] || {}).kind === KINDS.moreAdditions; k++) {
          parts.push(this.children[k].bytes.subarray(12));
        }
        const whole = Buffer.concat(parts);
        this._readAdditions(whole.subarray(0, bytes.length < 16 ? 0 : bytes.readUInt32LE(12)));
      });
    }
    return this.found;
  }

  _readAdditions(bytes) {
    // those of one of the walls come between a start and an end
    let depth = 0;
    for (let at = 4; at + 4 <= bytes.length; ) {
      const type = bytes[at];
      const name = bytes.readUInt16LE(at + 2);
      const [size, read, unit] = ADDITIONS[type] || [];
      if (!size || at + size > bytes.length) return;
      const length = size + (unit ? bytes.readUInt32LE(at + 4) * unit : 0);
      if (at + length > bytes.length) return;
      if (type === 0) depth++;
      else if (type === 1) depth--;
      else if (depth > 0) this.found.set('wall', true);
      else if (!this.found.has(name)) this.found.set(name, read(bytes, at));
      at += length;
    }
  }

  has(at, bit) {
    return (this.u16(at) & (1 << bit)) !== 0;
  }

  // red is the first byte
  color(at) {
    return at + 3 <= this.bytes.length ? this.bytes.toString('hex', at, at + 3).toUpperCase() : '000000';
  }

  first(kind) {
    return this.all(kind)[0];
  }

  // A format may be that of thousands of points, so nothing looks at all its records for each one
  all(kind) {
    if (!this.byKind) {
      this.byKind = new Map();
      this.children.forEach(child => {
        const same = this.byKind.get(child.kind);
        if (same) same.push(child);
        else this.byKind.set(child.kind, [child]);
      });
    }
    return this.byKind.get(kind) || NONE;
  }

  // the record after one of these
  after(kind, id) {
    const at = this.children.findIndex(child => child.kind === kind && child.u16(0) === id);
    return at < 0 ? undefined : this.children[at + 1];
  }
}

// MS-OSHARED 2.4.3
const CRC = Uint32Array.from({length: 256}, (_, i) => {
  let value = i << 24;
  for (let bit = 0; bit < 8; bit++) value = value < 0 ? (value << 1) ^ 0xaf : value << 1;
  return value & 0xffff;
});

const checksum = bytes => {
  let sum = 0;
  for (let i = 0; i < bytes.length; i++) sum = (sum << 8) ^ CRC[(sum >>> 24) ^ bytes[i]];
  return sum >>> 0;
};

const u32 = (...numbers) => {
  const bytes = Buffer.alloc(numbers.length * 4);
  numbers.forEach((number, i) => bytes.writeUInt32LE(number >>> 0, i * 4));
  return bytes;
};

// What the checksum of a line counts
const lineBytes = line => {
  const style = line.u16(4);
  return Buffer.concat([
    Buffer.from([line.u8(10), style === 5 ? 255 : style, line.u8(6) + 1, line.u8(8) & 1]),
    line.bytes.subarray(0, 4),
  ]);
};

// The properties of an area and what they are if the file does not say so
const FILL_IDS = Array.from({length: 0x1a8 - 0x180}, (_, i) => 0x180 + i).filter(id => id !== 0x19d);
const FILL_USUAL = new Map([
  [0x181, 0xffffff],
  [0x182, 0x10000],
  [0x183, 0xffffff],
  [0x184, 0x10000],
  [0x185, 0x20000000],
  [0x19c, 0x40000003],
  [0x19e, -1],
  [0x19f, -1],
  [0x1a0, 0x20000000],
  [0x1a2, -1],
  [0x1a3, -1],
  [0x1a4, 0x20000000],
  [0x1a6, -1],
  [0x1a7, -1],
]);

// null if it is one with a picture, a name or a list of colors
const fillBytes = ({extra}) => {
  const [list, picture] = extra || [[]];
  const props = new Map(FILL_USUAL);
  // is filled, fill the shape
  let flags = 0x14;
  let isPlain = !picture;
  list.forEach(([id, value]) => {
    if (id === 0x1bf) {
      const used = (value >> 16) & 0xff;
      flags = (flags & ~used) | (value & used);
    } else if (typeof value === 'string') isPlain = isPlain && !value;
    else props.set(id, value || 0);
  });
  if (!isPlain) return null;
  const has = bit => (flags >> bit) & 1;
  const numbers = [];
  FILL_IDS.forEach(id => numbers.push(id, props.get(id) || 0));
  numbers.push(0x1bb, has(4), 0x1bd, has(2), 0x1be, has(1));
  return u32(...numbers);
};

const MAX_DEPTH = 64;
const MAX_XML = 1 << 16;

// The XML of a record with another name for the first tag, or undefined if it is not what it should
// be. It goes to a file, so nothing gets there that is not known: only DrawingML, and no links
const cleanXml = (bytes, from, tag) => {
  const size = bytes.length >= from ? bytes.readUInt32LE(from - 4) : 0;
  // that of Excel has a few thousand bytes
  if (!size || size > MAX_XML) return undefined;
  const text = bytes.toString('utf8', from, from + size);
  const out = [];
  const texts = [];
  let isGood = true;
  let depth = 0;
  // extensions of newer versions have other names in them
  let skip = 0;
  const parser = new SaxParser();
  const refuse = () => {
    isGood = false;
  };
  parser.on('error', refuse);
  parser.on('doctype', refuse);
  parser.on('opentag', ({name, attributes}) => {
    depth++;
    if (skip || name === 'a:extLst') {
      skip++;
      return;
    }
    if (depth > MAX_DEPTH || !/^a:[A-Za-z0-9]+$/.test(name) || (depth === 1 && name !== `a:${tag}`)) refuse();
    const names = Object.keys(attributes).filter(key => key !== 'xmlns:a');
    if (attributes['xmlns:a'] !== (depth === 1 ? DRAWING : attributes['xmlns:a'] && DRAWING)) refuse();
    if (!names.every(key => /^[A-Za-z0-9]+$/.test(key))) refuse();
    const list = names.map(key => ` ${key}="${utils.xmlEncode(attributes[key])}"`);
    out.push(`<${depth === 1 ? `c:${tag}` : name}${list.join('')}>`);
  });
  parser.on('text', value => {
    if (skip || !value) return;
    texts.push(value);
    out.push(utils.xmlEncode(value));
  });
  parser.on('closetag', ({name}) => {
    depth--;
    if (skip) skip--;
    else out.push(`</${depth === 0 ? `c:${tag}` : name}>`);
  });
  try {
    parser.write(text).close();
  } catch (error) {
    return undefined;
  }
  return isGood ? {xml: out.join(''), text: texts.join('')} : undefined;
};

const LINES = [undefined, 'lgDash', 'sysDash', 'lgDashDot', 'lgDashDotDot'];
// how dark: three lines of Excel 5.0 have points and no color
const GRAY_LINES = {6: 'pct75', 7: 'pct50', 8: 'pct25'};
// in EMU, from the thinnest on
const HAIR = 3175;
const SINGLE = 12700;
const DOUBLE = 25400;
const WIDTHS = [HAIR, SINGLE, DOUBLE, 38100];

// the patterns of a cell, that a chart has too
const PATTERNS = [
  undefined,
  undefined,
  'pct50',
  'pct70',
  'pct25',
  'dkHorz',
  'dkVert',
  'dkDnDiag',
  'dkUpDiag',
  'smCheck',
  'trellis',
  'ltHorz',
  'ltVert',
  'ltDnDiag',
  'ltUpDiag',
  'smGrid',
  'openDmnd',
  'pct20',
  'pct10',
];

const CONTENT_TYPES = {emf: 'x-emf', wmf: 'x-wmf'};

const solid = (color, alpha) =>
  element('a:solidFill', {}, element('a:srgbClr', {val: color}, alpha < 100000 && element('a:alpha', {val: alpha})));

const none = () => element('a:noFill');

const lineXml = (color, width, dash) =>
  element('a:ln', {w: width}, solid(color), dash && element('a:prstDash', {val: dash}));

const noLine = () => element('a:ln', {}, none());

const UNDERLINES = {true: 'sng', double: 'dbl', singleAccounting: 'sng', doubleAccounting: 'dbl'};

const clamp = (value, min, max) => Math.min(Math.max(value, min), max);

class Looks {
  // `fonts` are as in the file. `addPicture` takes {extension, data} and gives an id
  constructor(styles, fonts, addPicture) {
    this.styles = styles;
    this.fonts = fonts;
    this.addPicture = addPicture;
    // the ones that the part does not have at its start
    this.namespaces = {};
    // how many things come out close to the file, and not the same
    this.near = 0;
  }

  // The colors that Excel gives to one series after another
  autoLine(index) {
    return this._auto(index, 24);
  }

  autoFill(index) {
    return this._auto(index, 16);
  }

  // the palette from some place on, and then what is before it
  _auto(index, from) {
    return this.styles.palette[(index + from) % 56].slice(2);
  }

  // The color of a property. It may be the one of the fill, lighter or darker
  propertyColor(value, fill = 'FFFFFF') {
    if (value & 0x8000000) {
      const index = value & 0xff;
      const {argb} = this.styles.color(index) || {};
      // after the palette come the color of a text and the one of the window
      if (!argb) return index === 65 ? 'FFFFFF' : '000000';
      return argb.slice(2);
    }
    let bytes = [value, value >> 8, value >> 16].map(byte => byte & 255);
    if (value & 0x10000000) {
      const [base, how, part] = bytes;
      if (base !== 0xf0) return fill;
      bytes = Array.from(Buffer.from(fill, 'hex'));
      if ((how & 15) === 1) bytes = bytes.map(byte => Math.round((byte * part) / 255));
      if ((how & 15) === 2) bytes = bytes.map(byte => Math.round(255 - ((255 - byte) * part) / 255));
    }
    return Buffer.from(bytes).toString('hex').toUpperCase();
  }

  // The XML that Excel 2007 wrote, if the old records are still those that it wrote
  _shapeXml(node, context, line, area, marker) {
    const record = node.all(KINDS.shapeXml).find(xml => xml.u16(12) === context);
    if (!record || record.bytes.length <= 24) return undefined;
    const parts = [];
    if (line) parts.push(lineBytes(line));
    if (area && !area.has(10, 0)) {
      const gel = node.first(KINDS.gel);
      const colors = (marker || area).bytes.subarray(0, 8);
      parts.push(gel ? fillBytes(gel) : Buffer.concat([colors, Buffer.from([area.u8(8)])]));
    }
    if (parts.includes(null) || checksum(Buffer.concat(parts)) !== record.u32(16)) return undefined;
    const clean = cleanXml(record.bytes, 24, 'spPr');
    return clean && clean.xml;
  }

  // `auto` is {color, width} of a line that has none of its own
  line(record, {color = '000000', width = HAIR} = {}) {
    if (!record || record.has(8, 0)) return lineXml(color, width);
    const style = record.u16(4);
    if (style === 5) return noLine();
    const own = record.color(0);
    const ownWidth = WIDTHS[clamp(record.i16(6), -1, 2) + 1];
    if (!GRAY_LINES[style]) return lineXml(own, ownWidth, LINES[style]);
    const colors = [
      element('a:fgClr', {}, element('a:srgbClr', {val: own})),
      element('a:bgClr', {}, element('a:srgbClr', {val: 'FFFFFF'})),
    ];
    return element('a:ln', {w: ownWidth}, element('a:pattFill', {prst: GRAY_LINES[style]}, colors));
  }

  pattern(name, fore, back) {
    return element(
      'a:pattFill',
      {prst: name},
      element('a:fgClr', {}, element('a:srgbClr', {val: fore})),
      element('a:bgClr', {}, element('a:srgbClr', {val: back}))
    );
  }

  // `auto` is the color of an area that has none of its own, or undefined if it is not filled
  fill(area, gel, auto) {
    if (!area || area.has(10, 0)) return auto ? solid(auto) : none();
    const pattern = area.u16(8);
    if (!pattern) return none();
    if (gel && gel.extra) {
      const fill = this._properties(gel, pattern);
      if (fill) return fill;
    }
    if (PATTERNS[pattern]) return this.pattern(PATTERNS[pattern], area.color(0), area.color(4));
    return solid(area.color(0));
  }

  _properties({extra: [list, picture]}, pattern) {
    const props = new Map(list);
    const number = (id, usual = 0) => (typeof props.get(id) === 'number' ? props.get(id) : usual);
    const alphaOf = id => Math.round((clamp(number(id, 0x10000), 0, 0x10000) / 0x10000) * 100000);
    const fore = this.propertyColor(number(0x181, 0xffffff));
    const back = this.propertyColor(number(0x183, 0xffffff), fore);
    const type = number(0x180);
    if (type === 0) return solid(fore, alphaOf(0x182));
    // the name of the pattern is in the language of the user
    if (type === 1) return this.pattern(PATTERNS[pattern] || 'pct50', fore, back);
    if (type === 2 || type === 3) {
      if (!picture) return undefined;
      const blip = element('a:blip', {...this.namespaces, 'r:embed': this.addPicture(picture)});
      const how =
        type === 2
          ? element('a:tile', {tx: 0, ty: 0, sx: 100000, sy: 100000, flip: 'none', algn: 'tl'})
          : element('a:stretch', {}, element('a:fillRect'));
      return element('a:blipFill', {}, blip, how);
    }
    // the third one follows the form that it is in, and an .xlsx has it for a box only
    if (type < 4 || type > 5) {
      if (type !== 7) this.near++;
      if (type > 7 || type < 4) return undefined;
    }
    return this._gradient({
      type,
      fore,
      back,
      number,
      colors: props.get(0x197),
      alphas: [alphaOf(0x182), alphaOf(0x184)],
    });
  }

  _gradient({type, fore, back, number, colors, alphas}) {
    const isPath = type === 5 || type === 6;
    let stops = [
      [0, fore, alphas[0]],
      [1, back, alphas[1]],
    ];
    // a list of colors: how many, a number that does not matter, the size, and then each with its place
    const list = Buffer.from(colors || '', 'hex');
    if (list.length >= 22 && list.readUInt16LE(4) === 8) {
      const own = [];
      const count = Math.min(list.readUInt16LE(0), Math.floor((list.length - 6) / 8), 100);
      for (let i = 0; i < count; i++) {
        const place = clamp(list.readInt32LE(10 + i * 8) / 0x10000, 0, 1);
        own.push([place, this.propertyColor(list.readInt32LE(6 + i * 8), fore), 100000]);
      }
      if (own.length > 1) stops = own;
    }
    // where the last color is: at the end, at the start or between, and then there are two gradients
    const focus = clamp(number(0x18c), -100, 100) / 100;
    if (focus < 0) stops = stops.map(([place, ...rest]) => [1 - place, ...rest]);
    const at = Math.abs(focus);
    const all = [];
    if (at > 0) stops.forEach(([place, ...rest]) => all.push([place * at, ...rest]));
    if (at < 1) stops.forEach(([place, ...rest]) => all.push([1 - place * (1 - at), ...rest]));
    if (isPath) all.forEach(stop => (stop[0] = 1 - stop[0]));
    all.sort((a, b) => a[0] - b[0]);
    const xml = all.map(([place, color, alpha]) =>
      element(
        'a:gs',
        {pos: Math.round(place * 100000)},
        element('a:srgbClr', {val: color}, alpha < 100000 && element('a:alpha', {val: alpha}))
      )
    );
    const part = value => Math.round(clamp(value / 0x10000, 0, 1) * 100000);
    const angle = (((90 + number(0x18b) / 0x10000) % 360) + 360) % 360;
    return element(
      'a:gradFill',
      {rotWithShape: 1},
      element('a:gsLst', {}, xml),
      isPath
        ? element(
            'a:path',
            {path: 'rect'},
            element('a:fillToRect', {
              l: part(number(0x18d)),
              t: part(number(0x18e)),
              r: 100000 - part(number(0x18f)),
              b: 100000 - part(number(0x190)),
            })
          )
        : element('a:lin', {ang: Math.round(angle * 60000) % 21600000, scaled: type === 7 ? 1 : 0})
    );
  }

  // The c:spPr of a box with a line around it. `line` and `area` are records of `node`
  shape(
    node,
    {line = node.first(KINDS.line), area = node.first(KINDS.area), autoLine, autoFill, context = 0, hasShadow} = {}
  ) {
    const xml = this._shapeXml(node, context, line, area);
    if (xml) return xml;
    return element(
      'c:spPr',
      {},
      this.fill(area, node.first(KINDS.gel), autoFill),
      this.line(line, autoLine),
      hasShadow &&
        element(
          'a:effectLst',
          {},
          element('a:outerShdw', {dist: 35921, dir: 2700000, algn: 'br'}, element('a:srgbClr', {val: '000000'}))
        )
    );
  }

  // The c:spPr of a line that is only a line
  stroke(node, line, auto, context = 0, area) {
    return this._shapeXml(node, context, line, area) || element('c:spPr', {}, this.line(line, auto));
  }

  // The c:spPr of what is around a chart, a title or a legend
  frame(frame, autoFill) {
    if (!frame) return undefined;
    return this.shape(frame, {autoFill, hasShadow: frame.u16(0) === 4});
  }

  markerShape(node, marker, color) {
    const xml = this._shapeXml(node, 1, undefined, node.first(KINDS.area), marker);
    if (xml) return xml;
    const isAuto = !marker || marker.has(10, 0);
    const line = isAuto ? color : marker.color(0);
    const fill = isAuto ? color : marker.color(4);
    return element(
      'c:spPr',
      {},
      marker && marker.has(10, 4) ? none() : solid(fill),
      marker && marker.has(10, 5) ? noLine() : lineXml(line, SINGLE / 2)
    );
  }

  // The font of a text: a:defRPr, or the a:rPr of a part of it
  font(index, color, tag = 'a:defRPr', more = {}) {
    const font = this.styles.font(index) || {};
    const attributes = {...more, sz: font.size ? clamp(Math.round(font.size * 100), 100, 400000) : undefined};
    if (font.name) {
      Object.assign(attributes, {b: font.bold ? 1 : 0, i: font.italic ? 1 : 0});
      attributes.u = UNDERLINES[font.underline];
      if (font.strike) attributes.strike = 'sngStrike';
      if (font.vertAlign) attributes.baseline = font.vertAlign === 'superscript' ? 30000 : -25000;
    }
    const names = font.name ? ['a:latin', 'a:ea', 'a:cs'].map(name => element(name, {typeface: font.name})) : [];
    return element(tag, attributes, color && solid(color), names);
  }

  // what the checksum of a text counts
  _textBytes(index, color, turn, across, down, order) {
    const raw = this.fonts[index > 4 ? index - 1 : index];
    if (!raw) return undefined;
    const [name, height, flags, , weight, position, underline, family, charset] = raw;
    let bits = weight > 400 ? 1 : 0;
    // italic, underlined, outline, shadow, and a line through it
    [flags & 2, underline, flags & 16, flags & 32, 0, 0, flags & 8].forEach((is, i) => {
      if (is) bits |= 2 << i;
    });
    const numbers = Buffer.alloc(8);
    numbers.writeUInt16LE(weight & 0xffff, 0);
    numbers.writeUInt16LE(position & 0xffff, 2);
    numbers.set([underline, family, charset, 0], 4);
    return Buffer.concat([
      Buffer.from(name, 'utf16le'),
      u32(height, bits),
      numbers,
      Buffer.from(color, 'hex'),
      Buffer.from([0]),
      u32(0x10d),
      Buffer.from([turn & 255]),
      u32(across, down),
      Buffer.from([order]),
    ]);
  }

  // The XML of a text by Excel 2007. `where` is [turn, across, down, order]
  textXml(node, index, color, where) {
    const record = node.first(KINDS.textXml);
    if (!record || record.bytes.length <= 20) return undefined;
    const bytes = this._textBytes(index, color, ...where);
    if (!bytes || checksum(bytes) !== record.u32(12)) return undefined;
    const clean = cleanXml(record.bytes, 20, 'txPr');
    return clean && clean.xml;
  }

  // The same with the text itself. Its checksum is not needed: it must be the same text
  richXml(node, text) {
    const record = node.first(KINDS.richXml);
    if (!record || record.bytes.length <= 20) return undefined;
    const clean = cleanXml(record.bytes, 20, 'rich');
    return clean && clean.text === text.replace(/[\r\n]/g, '') ? clean.xml : undefined;
  }
}

// How a text is turned: up to 90 is up, up to 180 is down, and 255 is one letter above the other
const turnOf = turn => {
  if (turn === 255) return {rot: 0, vert: 'wordArtVert'};
  if (turn > 180) return {};
  return {rot: (turn > 90 ? turn - 90 : -turn) * 60000, vert: 'horz'};
};

module.exports = {
  KINDS,
  PATTERNS,
  Record,
  Looks,
  turnOf,
  clamp,
  cleanXml,
  checksum,
  solid,
  none,
  noLine,
  CONTENT_TYPES,
  HAIR,
  SINGLE,
  DOUBLE,
};
