// The looks that Excel 2007 keeps by themselves in an .xls, as a list of properties. A range that is
// sorted by a color uses one, and only its colors matter. MS-XLS 2.4.97 and 2.5.283
const {PATTERNS} = require('./styles');

const FILL = 0;
const FRONT = 1;
const BACK = 2;
const GRADIENT = 3;
const STOP = 4;
const TEXT = 5;
const SIZES = {[FILL]: 1, [FRONT]: 8, [BACK]: 8, [GRADIENT]: 44, [STOP]: 18, [TEXT]: 8};

const colorOf = (bytes, styles) => {
  const kind = Math.floor(bytes[0] / 2);
  const tint = Math.round((bytes.readInt16LE(2) / 32767) * 1e6) / 1e6;
  return styles.fullColor(kind, kind === 2 ? bytes.readUInt32LE(4) : bytes[1], tint);
};

const gradientOf = (bytes, stops) => {
  if (stops.length < 2) return undefined;
  const [degree, left, , top] = [4, 12, 20, 28].map(at => bytes.readDoubleLE(at) || 0);
  if (!bytes.readUInt32LE(0)) return {type: 'gradient', gradient: 'angle', degree, stops};
  return {type: 'gradient', gradient: 'path', center: {left, top}, stops};
};

// The fill and the color of the text of a record, or undefined if it has none or is damaged
module.exports = (bytes, styles) => {
  if (bytes.length < 6) return undefined;
  const found = {};
  const stops = [];
  let at = 6;
  for (let left = bytes.readUInt16LE(4); left > 0; left--) {
    if (at + 4 > bytes.length) return undefined;
    const [what, size] = [bytes.readUInt16LE(at), bytes.readUInt16LE(at + 2)];
    const data = bytes.subarray(at + 4, at + size);
    if (size < 4 + (SIZES[what] || 0) || at + size > bytes.length) return undefined;
    if (what === STOP) {
      const position = data.readDoubleLE(2);
      const color = colorOf(data.subarray(10), styles);
      if (!color || !(position >= 0 && position <= 1)) return undefined;
      stops.push({position, color});
    } else if (SIZES[what]) {
      found[what] = data;
    }
    at += size;
  }
  const color = what => (found[what] ? colorOf(found[what], styles) : undefined);
  const look = {isExact: true};
  const textColor = color(TEXT);
  if (textColor) look.font = {color: textColor};
  if (found[GRADIENT]) {
    look.fill = gradientOf(found[GRADIENT], stops);
  } else if (found[FILL] || found[FRONT] || found[BACK]) {
    const pattern = found[FILL] ? PATTERNS[found[FILL][0]] || 'none' : 'solid';
    look.fill = {type: 'pattern', pattern, fgColor: color(FRONT), bgColor: color(BACK)};
  }
  return look.fill || look.font ? look : undefined;
};
