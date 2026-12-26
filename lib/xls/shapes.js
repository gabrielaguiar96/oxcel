// The shapes and text boxes of an .xls, as the XML of an .xlsx. MS-ODRAW has them with the numbers
// of a list of properties, and MS-XLS has their texts.
/* eslint-disable no-bitwise, no-mixed-operators */
const utils = require('../utils/utils');
const {Looks, solid, none, noLine, clamp, PATTERNS: CELL_PATTERNS} = require('./chart-looks');
const {element} = require('./xml');
const {presetOf} = require('./shape-presets');
const Path = require('./shape-path');

// a color or a size of the format is a number with 16 bits after the point
const ONE = 65536;
const TURN = 21600000;
const PIXEL = 9525;
// the most that the corner of a shape can be round
const HALF = 10800;

// The properties of a shape by their number, and those that all the shapes of the file have
const propsOf = ({props}, usual) => {
  const all = new Map(props);
  if (usual) {
    usual.forEach((value, id) => {
      if (!all.has(id)) all.set(id, value);
      // 16 yes or no in one number, and which of them it says
      else if ((id & 63) === 63) {
        const own = all.get(id);
        const used = (own >>> 16) & 0xffff;
        const more = (value >>> 16) & ~used & 0xffff;
        all.set(id, ((used | more) << 16) | (own & used) | (value & more));
      }
    });
  }
  return all;
};

const flagOf = (props, id, bit, usual) => {
  const flags = props.get(id) || 0;
  return flags & (ONE << bit) ? (flags & (1 << bit)) !== 0 : usual;
};

const DASHES = [
  undefined,
  'sysDash',
  'sysDot',
  'sysDashDot',
  'sysDashDotDot',
  'dot',
  'dash',
  'lgDash',
  'dashDot',
  'lgDashDot',
  'lgDashDotDot',
];
const COMPOUNDS = [undefined, 'dbl', 'thickThin', 'thinThick', 'tri'];
const ENDS = [undefined, 'triangle', 'stealth', 'diamond', 'oval', 'arrow'];
const SIZES = ['sm', 'med', 'lg'];
const MAX_WIDTH = 20116800;

// The turn and the sides of a shape, for the a:xfrm. An .xls turns it first, and then it changes its
// sides. An .xlsx does that the other way around, so one that has other sides turns back
const turnOf = ({shape = []}, props) => {
  const [flipH, flipV] = [0x40, 0x80].map(bit => ((shape[1] || 0) & bit ? 1 : undefined));
  let rot = ((Math.round(((props.get(4) || 0) / ONE) * 60000) % TURN) + TURN) % TURN;
  // at 45 degrees `straight` must say the same as before
  if (!flipH !== !flipV && rot) rot = TURN - rot - (rot % (TURN / 4) === TURN / 8 ? 1 : 0);
  return {rot: rot || undefined, flipH, flipV};
};

// The place of a shape that is more on its side than up is the one that it would have on its side
const straight = (box, {rot = 0}) => {
  const angle = rot % (TURN / 2);
  if (angle < TURN / 8 || angle >= (TURN / 8) * 3) return box;
  const {x, y, cx, cy} = box;
  return {x: x + (cx - cy) / 2, y: y + (cy - cx) / 2, cx: cy, cy: cx};
};

const frameOf = ({x, y, cx, cy}, turn, tag = 'a:xfrm', ...more) =>
  element(
    tag,
    turn,
    element('a:off', {x: Math.round(x), y: Math.round(y)}),
    element('a:ext', {cx: Math.round(cx), cy: Math.round(cy)}),
    ...more
  );

// The parts of a text with the same font: [{font, text}]. `runs` has a place and a font for each,
// and the last one says only where the text ends
const piecesOf = (text, runs = []) => {
  const pieces = [];
  let at = 0;
  for (let i = 0; i < runs.length && at < text.length; i += 2) {
    // a damaged file must not have the same text again and again
    const from = Math.max(runs[i], at);
    const to = i + 2 < runs.length ? runs[i + 2] : text.length;
    if (i === 0 && from > 0) pieces.push({text: text.slice(0, from)});
    if (to > from && from < text.length) pieces.push({font: runs[i + 1], text: text.slice(from, to)});
    at = Math.max(from, to);
  }
  if (!pieces.length && text) pieces.push({text});
  return pieces;
};

const ALIGNS = [undefined, 'l', 'ctr', 'r', 'just', undefined, undefined, 'dist'];
const ANCHORS = [undefined, 't', 'ctr', 'b', 'just', undefined, undefined, 'dist'];
const DIRECTIONS = [undefined, 'wordArtVert', 'vert270', 'vert'];

// An .xls says at which side of its box a text is, as for a cell. An .xlsx says it for the lines of the
// text, that go from the bottom to the top, or down, if the text is turned. The result is where a line
// starts and where the first one is
const OTHER_ENDS = {l: 'r', r: 'l', t: 'b', b: 't'};
const turnedText = (align, anchor, rotation) => {
  if (!DIRECTIONS[rotation]) return [align, anchor];
  const along = {t: 'l', b: 'r'}[anchor] || anchor;
  const across = {l: 't', r: 'b'}[align] || align;
  if (rotation === 2) return [OTHER_ENDS[along] || along, across];
  return [along, rotation === 3 ? OTHER_ENDS[across] || across : across];
};

// Excel leaves this room around a text if nobody says how much. It is more if the letters are big
const roomFor = size => {
  const pick = list => list.find(([least]) => size >= least)[1];
  return {
    across: pick([[18, 45720], [12, 36576], [0, 27432]]),
    down: pick([[18, 41148], [14, 32004], [12, 27432], [10, 22860], [0, 18288]]),
  };
};

const ARC = 19;
const LINE = 20;
// what is inside of a quarter of an ellipse, and then its edge
const QUARTER = [
  [320, 0],
  [321, 0],
  [322, 21600],
  [323, 21600],
  [325, [-21600, 0, 21600, 43200, 0, 0, 21600, 21600, 0, 21600, -21600, 0, 21600, 43200, 0, 0, 21600, 21600]],
  [326, [0xa604, 0x0001, 0x6000, 0xab00, 0x8000, 0xa604, 0xaa00, 0x8000]],
];

// The XML of what a shape has the form of, and whether a part of it is not known
const geometryOf = (type, props, box) => {
  // Excel 5.0 has the size of a round corner in pixels, and not as a part of the shape
  if (props.get('corner')) {
    const least = Math.max(Math.min(box.cx, box.cy), 1);
    props.set(327, clamp(Math.round((props.get('corner') * PIXEL * HALF) / least), 0, HALF));
  }
  const isDrawn = Array.isArray(props.get(325)) && props.get(325).length > 1;
  if (isDrawn || type === ARC) {
    const path = new Path(isDrawn ? props : new Map(QUARTER), box);
    if (path.xml) return {xml: path.xml, isDrawn: true, isLost: path.isLost};
  }
  const handles = Array.from({length: 10}, (_, i) => props.get(327 + i)).map(value =>
    typeof value === 'number' ? value : undefined
  );
  const preset = presetOf(type, handles, box) || {name: 'rect', adjusts: [], isLost: true};
  const adjusts = preset.adjusts.map(([name, value]) => element('a:gd', {name, fmla: `val ${value}`}));
  return {...preset, xml: element('a:prstGeom', {prst: preset.name}, element('a:avLst', {}, adjusts))};
};

// The names of the patterns in English. In another language they are not known
const PATTERNS = {
  'dark downward diagonal': 'dkDnDiag',
  'dark horizontal': 'dkHorz',
  'dark upward diagonal': 'dkUpDiag',
  'dark vertical': 'dkVert',
  'dashed downward diagonal': 'dashDnDiag',
  'dashed horizontal': 'dashHorz',
  'dashed upward diagonal': 'dashUpDiag',
  'dashed vertical': 'dashVert',
  'diagonal brick': 'diagBrick',
  divot: 'divot',
  'dotted diamond': 'dotDmnd',
  'dotted grid': 'dotGrid',
  'horizontal brick': 'horzBrick',
  'large checker board': 'lgCheck',
  'large confetti': 'lgConfetti',
  'large grid': 'lgGrid',
  'light downward diagonal': 'ltDnDiag',
  'light horizontal': 'ltHorz',
  'light upward diagonal': 'ltUpDiag',
  'light vertical': 'ltVert',
  'narrow horizontal': 'narHorz',
  'narrow vertical': 'narVert',
  'outlined diamond': 'openDmnd',
  plaid: 'plaid',
  shingle: 'shingle',
  'small checker board': 'smCheck',
  'small confetti': 'smConfetti',
  'small grid': 'smGrid',
  'solid diamond': 'solidDmnd',
  sphere: 'sphere',
  trellis: 'trellis',
  wave: 'wave',
  weave: 'weave',
  'wide downward diagonal': 'wdDnDiag',
  'wide upward diagonal': 'wdUpDiag',
  zigzag: 'zigZag',
};
const PARTS = [5, 10, 20, 25, 30, 40, 50, 60, 70, 75, 80, 90];

// The name of a pattern, or the one that is as dark if nobody knows it. Its picture has eight rows
// of eight points
const patternOf = (name, medium) => {
  const key = String(name || '').trim().toLowerCase();
  const [, percent] = /^(\d{1,2}) ?%$/.exec(key) || [];
  if (PARTS.includes(Number(percent))) return {name: `pct${percent}`};
  if (Object.prototype.hasOwnProperty.call(PATTERNS, key)) return {name: PATTERNS[key]};
  let dark = 32;
  if (medium && medium.extension === 'bmp' && medium.buffer.length === 14 + 40 + 8 + 32) {
    dark = 0;
    for (let row = 0; row < 8; row++) {
      for (let byte = medium.buffer[62 + row * 4]; byte; byte &= byte - 1) dark++;
    }
  }
  const far = value => Math.abs(value - dark / 0.64);
  const near = PARTS.reduce((best, one) => (far(one) < far(best) ? one : best));
  return {name: `pct${near}`, isLost: true};
};

// How the shapes of a sheet look
class ShapeLooks extends Looks {
  // `mediumOf` takes the number of a picture, and `addPicture` that picture
  constructor(styles, addPicture, mediumOf) {
    super(styles, undefined, addPicture);
    this.mediumOf = mediumOf;
    this.namespaces = {'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'};
  }

  // The XML and whether it is not all that the file has
  fillOf(props) {
    if (!flagOf(props, 447, 4, true)) return {xml: none()};
    if (props.has('pattern')) {
      const back = this.propertyColor(this._number(props, 387, 0xffffff));
      return {xml: this.pattern(CELL_PATTERNS[props.get('pattern')] || 'pct50', this.foreOf(props), back)};
    }
    const type = props.get(384) || 0;
    const medium = type > 0 && type < 4 ? this.mediumOf(props.get(390)) : undefined;
    if (type === 1) {
      // Excel 2003 may have it only in the text for the blind
      const {name, isLost} = patternOf(props.get(391) || props.get(897), medium);
      const fore = this.foreOf(props);
      const back = this.propertyColor(this._number(props, 387, 0xffffff), fore);
      return {xml: this.pattern(name, fore, back), isLost};
    }
    // the last one is the color of the window
    if (type === 9) return {xml: solid('FFFFFF')};
    const extra = [Array.from(props), medium];
    const xml = this._properties({extra}) || (type === 8 && this._properties({extra: [[...props, [384, 7]]]}));
    return xml ? {xml} : {xml: solid(this.foreOf(props)), isLost: true};
  }

  _number(props, id, usual) {
    const value = props.get(id);
    return typeof value === 'number' ? value : usual;
  }

  foreOf(props) {
    return this.propertyColor(this._number(props, 385, 0xffffff));
  }

  // the color of a line
  inkOf(props) {
    return this.propertyColor(this._number(props, 448, 0), this.foreOf(props));
  }

  lineOf(props) {
    if (!flagOf(props, 511, 3, true)) return {xml: noLine()};
    const number = (id, usual) => this._number(props, id, usual);
    const end = (tag, id, width, length) => {
      const type = ENDS[number(id)];
      return type && element(tag, {type, w: SIZES[number(width, 1)], len: SIZES[number(length, 1)]});
    };
    const parts = number(462, 0) ? [] : props.get(463) || [];
    const custom = [];
    for (let i = 0; i + 1 < Math.min(parts.length, 64); i += 2) {
      custom.push(element('a:ds', {d: clamp(parts[i], 0, 1000) * 100000, sp: clamp(parts[i + 1], 0, 1000) * 100000}));
    }
    const joins = [element('a:bevel'), element('a:miter', {lim: 800000}), element('a:round')];
    return {
      xml: element(
        'a:ln',
        {
          w: clamp(number(459, 9525), 0, MAX_WIDTH),
          cap: ['rnd', 'sq'][number(471, 2)],
          cmpd: COMPOUNDS[number(461, 0)],
        },
        solid(this.inkOf(props), this.alphaOf(props, 449)),
        custom.length ? element('a:custDash', {}, custom) : DASHES[number(462)] && element('a:prstDash', {val: DASHES[number(462)]}),
        joins[number(470, 2)] || joins[2],
        end('a:headEnd', 464, 466, 467),
        end('a:tailEnd', 465, 468, 469)
      ),
      // a line may have a pattern
      isLost: number(452, 0) !== 0,
    };
  }

  alphaOf(props, id) {
    return Math.round((clamp(this._number(props, id, ONE), 0, ONE) / ONE) * 100000);
  }

  shadowOf(props) {
    if (!flagOf(props, 575, 1, false)) return {};
    const [x, y] = [this._number(props, 517, 25400), this._number(props, 518, 25400)];
    const angle = Math.round((Math.atan2(y, x) * TURN) / 2 / Math.PI);
    const color = this.propertyColor(this._number(props, 513, 0x808080), this.foreOf(props));
    const alpha = this.alphaOf(props, 516);
    return {
      xml: element(
        'a:effectLst',
        {},
        element(
          'a:outerShdw',
          {dist: clamp(Math.round(Math.hypot(x, y)), 0, 2147483647), dir: (angle + TURN) % TURN, algn: 'ctr', rotWithShape: 0},
          element('a:srgbClr', {val: color}, alpha < 100000 && element('a:alpha', {val: alpha}))
        )
      ),
      // two of them, or one that lies on the ground
      isLost: this._number(props, 512, 0) !== 0,
    };
  }

  // The text in a shape
  textOf({text = '', runs, textFlags = 0, textRotation = 0, props: own}, props) {
    const pieces = piecesOf(text, runs);
    const align = ALIGNS[(textFlags >> 1) & 7] || 'l';
    const anchor = ANCHORS[(textFlags >> 4) & 7] || 't';
    const [first] = pieces;
    const {size = 10} = (first && this.styles.font(first.font)) || {};
    // LibreOffice says how much, and not that it is not automatic
    const hasInset = own.some(([id]) => id >= 129 && id <= 132);
    const isAuto = flagOf(hasInset ? new Map(own) : props, 191, 3, false);
    const inset = (id, usual, is) => {
      if (isAuto) return is ? usual : 0;
      return this._number(props, id, id % 2 ? 91440 : 45720);
    };
    const room = roomFor(size);
    const [algn, side] = turnedText(align, anchor, textRotation);
    const paragraphs = [{parts: []}];
    pieces.forEach(({font, text: letters}) => {
      letters.split(/\r\n?|\n/).forEach((line, i) => {
        if (i) paragraphs.push({parts: []});
        const paragraph = paragraphs[paragraphs.length - 1];
        // the height of an empty one
        paragraph.font = font;
        if (line) {
          const run = [this._runFont(font, 'a:rPr'), `<a:t>${utils.xmlEncode(line)}</a:t>`];
          paragraph.parts.push(element('a:r', {}, run));
        }
      });
    });
    return element(
      'xdr:txBody',
      {},
      element(
        'a:bodyPr',
        {
          vertOverflow: 'clip',
          horzOverflow: 'clip',
          vert: DIRECTIONS[textRotation],
          wrap: props.get(133) === 2 ? 'none' : 'square',
          lIns: inset(129, room.across, align !== 'r'),
          tIns: inset(130, room.down, anchor !== 'b'),
          rIns: inset(131, room.across, align !== 'l'),
          bIns: inset(132, room.down, anchor !== 't'),
          anchor: side,
          // it does not turn with the shape
          upright: 1,
        },
        flagOf(props, 191, 1, false) && element('a:spAutoFit')
      ),
      element('a:lstStyle'),
      paragraphs.map(({parts, font}) =>
        element(
          'a:p',
          {},
          element('a:pPr', {algn, rtl: props.get(139) === 1 ? 1 : 0}),
          parts.length ? parts : this._runFont(font, 'a:endParaRPr')
        )
      )
    );
  }

  _runFont(index, tag) {
    const {color} = this.styles.font(index) || {};
    return this.font(index, this._textColor(color), tag);
  }

  _textColor(color) {
    return color && color.argb ? color.argb.slice(2) : '000000';
  }
}

module.exports = {ShapeLooks, propsOf, flagOf, turnOf, straight, frameOf, piecesOf, geometryOf, LINE, DASHES, ONE};
