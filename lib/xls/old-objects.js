// The shapes of Excel 5.0 and 95, as those of Excel 97. The old format has only a few forms, and the
// lines and patterns of a cell
/* eslint-disable no-bitwise */
const {clamp} = require('./chart-looks');

const GROUP = 0;
const LINE = 1;
const ARC = 4;
const POLYGON = 9;
// the form that Excel 97 has for each kind
const PRESETS = {[LINE]: 20, 2: 1, 3: 3, [ARC]: 19, 6: 202, 8: 75};
const ROUNDED = 2;

// the number of a color, and not the color itself
const INDEX = 0x8000000;
const TEXT = 64;
const WINDOW = 65;
const ONE = 65536;
// yes or no, and that the shape says it
const on = bit => 0x10001 * (1 << bit);
const off = bit => 0x10000 * (1 << bit);

const FLIP_H = 0x40;
const FLIP_V = 0x80;
// where a line starts: at the left and top, at the right and top, and so on
const LINE_FLIPS = [0, FLIP_H, FLIP_H | FLIP_V, FLIP_V];
// the quarter of the circle: right and top, left and top, and so on
const ARC_FLIPS = [0, FLIP_H, FLIP_H | FLIP_V, FLIP_V];

const WIDTHS = [3175, 12700, 25400, 38100];
const DASHES = [0, 7, 1, 9, 10];
// Three lines have points and no color: a dark one, a medium one and a light one, with the numbers
// that they have in a chart too. One sees through them here, because not every program shows a line
// with a pattern
const GRAYS = {6: 0.75, 7: 0.5, 8: 0.25};
// Microsoft has this number for no line, and says that nothing uses it. LibreOffice has 255
const NULL_LINE = 5;
const NO_LINE = 255;

const BUTTON = 7;
// the color of a button in Windows
const FACE = 67;

// an arrow at the end, or at the start too: with two lines, or filled
const ARROWS = [undefined, [5], [1], [5, 5], [1, 1]];

const lineOf = ([color, style, width, isAuto], props) => {
  if (isAuto & 1) {
    props.push([448, INDEX | TEXT], [459, WIDTHS[1]], [511, on(3)]);
    return;
  }
  if (style === NO_LINE || style === NULL_LINE) {
    props.push([511, off(3)]);
    return;
  }
  props.push([448, INDEX | color], [459, WIDTHS[Math.min(width, 3)]], [462, DASHES[style] || 0], [511, on(3)]);
  if (GRAYS[style]) props.push([449, GRAYS[style] * ONE]);
};

const fillOf = ([back, fore, pattern, isAuto], props) => {
  if (isAuto & 1) {
    props.push([385, INDEX | WINDOW], [447, on(4)]);
    return;
  }
  props.push([385, INDEX | fore], [387, INDEX | back], [447, pattern ? on(4) : off(4)]);
  if (pattern > 1) props.push(['pattern', pattern]);
};

// The same shape as one of Excel 97. `props` may have two names that are not numbers: `pattern` is
// the one of a cell, and `corner` the size of a round one in pixels
const fromOld = shape => {
  const {kind, old, textFlags = 0, children, points = [], control} = shape;
  if (!old) return shape;
  const props = [...shape.props];
  if (control) {
    // a button has a color, and one sees through the others
    if (kind === BUTTON) props.push([385, INDEX | FACE], [448, INDEX | TEXT]);
    else props.push([447, off(4)], [511, off(3)]);
    return {...shape, props};
  }
  const {fill, line, frame = 0, start = 0, ends = 0, state = 0} = old;
  let flips = 0;
  let preset = PRESETS[kind] || 0;
  if (fill) fillOf(fill, props);
  if (line) lineOf(line, props);
  if (kind === LINE) {
    flips = LINE_FLIPS[start] || 0;
    const [end, other] = ARROWS[ends & 15] || [];
    const [wide, long] = [(ends >> 4) & 15, (ends >> 8) & 15].map(size => clamp(size, 0, 2));
    if (other) props.push([464, other], [466, wide], [467, long]);
    if (end) props.push([465, end], [468, wide], [469, long]);
  }
  if (kind === ARC) flips = ARC_FLIPS[start] || 0;
  if (kind === POLYGON) {
    // the places in it are parts of its size
    props.push([322, 16384], [323, 16384], [325, points.map(place => Math.min(place, 16384))]);
    // Microsoft says that the first bit closes it, and LibreOffice takes another one
    props.push([324, state & 0x101 ? 1 : 0]);
  }
  // a black shadow
  if (frame & 2) props.push([513, INDEX | TEXT], [575, on(1)]);
  // a box with a text and a picture can have them too
  if ([1, 75, 202].includes(preset) && frame & 1) {
    preset = ROUNDED;
    props.push(['corner', (frame >> 2) & 255]);
  }
  // Excel leaves some room around the text, and the box may have the size of it
  if (shape.text !== undefined) props.push([191, on(3) | (textFlags & 0x80 ? on(1) : 0)]);
  return {
    ...shape,
    props,
    preset,
    shape: kind === GROUP ? undefined : [undefined, flips],
    children: children && children.map(fromOld),
  };
};

module.exports = {fromOld, ROUNDED};
