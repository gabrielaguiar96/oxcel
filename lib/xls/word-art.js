// The WordArt of Excel 97 to 2003: a shape whose words have its form. An .xlsx has it as a box whose
// text is bent, and Excel 2007 makes the same of an old one.
//
// The handles are parts of 21600 there, and of 100000 here. They count from the same side
const utils = require('../utils/utils');
const {noLine, none, clamp} = require('./chart-looks');
const {element} = require('./xml');
const {flagOf, ONE} = require('./shapes');

const FULL = 21600;
const HALF = 10800;

const same = ([a]) => [a / FULL];
// a deflated one counts in the shorter side in an .xlsx
const tall = ([a], {cx, cy}) => [((a / FULL) * cy) / (Math.min(cx, cy) || cy || 1)];
const wave = ([a, b]) => [a / FULL, (b - HALF) / FULL];
// degrees with 16 bits after the point, and how far the inner edge is from the middle
const arc = ([turn, inner]) => [(((((turn / ONE) % 360) + 360) % 360) * 60000) / 100000, inner / HALF];

const TOP = 180 * ONE;
const LEFT = -11730944;
const ANGLES = [0, 21599999];
const EDGES = [0, 99000];
const WAVE = [-10000, 10000];

// [name, the usual handles of an .xls, the least and the most of each in an .xlsx, how to get there],
// from the number 136 on
const WARPS = [
  ['Plain', [10800], [[30000, 70000]]],
  ['Stop', [4800], [[14286, 50000]]],
  ['Triangle', [10800], [[0, 100000]]],
  ['TriangleInverted', [10800], [[0, 100000]]],
  ['Chevron', [5400], [[0, 50000]]],
  ['ChevronInverted', [16200], [[50000, 100000]]],
  ['RingInside', [13500], [[50000, 99000]]],
  ['RingOutside', [13500], [[50000, 99000]]],
  ['ArchUp', [TOP], [ANGLES], arc],
  ['ArchDown', [0], [ANGLES], arc],
  ['Circle', [LEFT], [ANGLES], arc],
  ['Button', [TOP], [ANGLES], arc],
  ['ArchUpPour', [TOP, 5400], [ANGLES, EDGES], arc],
  ['ArchDownPour', [0, 5400], [ANGLES, EDGES], arc],
  ['CirclePour', [LEFT, 5400], [ANGLES, EDGES], arc],
  ['ButtonPour', [TOP, 5400], [ANGLES, [40000, 99000]], arc],
  ['CurveUp', [9931], [[0, 56338]]],
  ['CurveDown', [9391], [[0, 56338]]],
  ['CascadeUp', [9600], [[28570, 100000]]],
  ['CascadeDown', [9600], [[28570, 100000]]],
  ['Wave1', [2809, 10800], [[0, 20000], WAVE], wave],
  ['Wave2', [2809, 10800], [[0, 20000], WAVE], wave],
  ['DoubleWave1', [1404, 10800], [[0, 12500], WAVE], wave],
  ['Wave4', [1404, 10800], [[0, 12500], WAVE], wave],
  ['Inflate', [2945], [[0, 20000]]],
  ['Deflate', [4050], [[0, 37500]], tall],
  ['InflateBottom', [14706], [[60000, 100000]]],
  ['DeflateBottom', [11475], [[6250, 100000]], tall],
  ['InflateTop', [6894], [[0, 50000]]],
  ['DeflateTop', [10125], [[0, 93750]]],
  ['DeflateInflate', [6054], [[5000, 95000]]],
  ['DeflateInflateDeflate', [6054], [[3000, 47000]]],
  ['FadeRight', [7200], [[0, 49999]]],
  ['FadeLeft', [7200], [[0, 49999]]],
  ['FadeUp', [7200], [[0, 49999]]],
  ['FadeDown', [7200], [[0, 49999]]],
  ['SlantUp', [12000], [[0, 71431]]],
  ['SlantDown', [9600], [[28569, 100000]]],
  ['CanUp', [18514], [[66667, 100000]]],
  ['CanDown', [3086], [[0, 33333]]],
];
const FIRST = 136;
// these come from an older program. Only the first one is flat, like all of them in Excel 2007
const FLAT = 24;
const LAST_FLAT = 31;

const isWordArt = type => (type >= FLAT && type <= LAST_FLAT) || (type >= FIRST && type < FIRST + WARPS.length);

// a handle at its end in an .xls may be a little after its end in an .xlsx
const NEAR = 1000;

// The form, and whether a handle is where an .xlsx cannot have it
const warpOf = (type, props, box) => {
  const [name, usual, limits, convert = same] = WARPS[type - FIRST] || ['NoShape', [], []];
  const handles = usual.map((value, i) => (typeof props.get(327 + i) === 'number' ? props.get(327 + i) : value));
  const wanted = (limits.length ? convert(handles, box) : []).map(value => Math.round(value * 100000));
  const guides = limits.map(([least, most], i) => clamp(wanted[i], least, most));
  const xml = element(
    'a:prstTxWarp',
    {prst: `text${name}`},
    element(
      'a:avLst',
      {},
      guides.map((value, i) =>
        element('a:gd', {
          name: guides.length > 1 ? `adj${i + 1}` : 'adj',
          fmla: `val ${value}`,
        })
      )
    )
  );
  return {xml, isLost: guides.some((value, i) => Math.abs(value - wanted[i]) > NEAR)};
};

// each line as wide as the shape, in the middle, left, right, and as wide with room in the letters or words
const ALIGNS = ['dist', 'ctr', 'l', 'r', 'dist', 'just'];
// more than this of the same look for one line after the other is there only once
const MAX_LOOKS = 16384;

// The words, or undefined
const wordsOf = props => {
  const words = props.get(192);
  return typeof words === 'string' && words.trim() ? words : undefined;
};

// `looks` is a ShapeLooks. The result is the XML of the box and its text, and whether it is not all
// that the file has
const wordArtOf = (type, props, box, looks) => {
  const is = bit => flagOf(props, 255, bit, false);
  const number = (id, usual) => (typeof props.get(id) === 'number' ? props.get(id) : usual);
  const fill = looks.fillOf(props);
  const line = looks.lineOf(props);
  const shadow = looks.shadowOf(props);
  const size = clamp(Math.round((number(195, 36 * ONE) / ONE) * 100), 100, 400000);
  const space = (number(196, ONE) - ONE) / ONE;
  const font = props.get(197);
  // Excel itself has names of up to 31 letters
  const typeface = typeof font === 'string' && font && font.length < 256 ? font : undefined;
  const attributes = {
    sz: size,
    b: is(5) ? 1 : 0,
    i: is(4) ? 1 : 0,
    u: is(3) ? 'sng' : undefined,
    strike: is(0) ? 'sngStrike' : undefined,
    kern: is(12) ? 10 : undefined,
    cap: is(1) ? 'small' : undefined,
    spc: clamp(Math.round(space * size), -400000, 400000) || undefined,
    normalizeH: is(7) ? 1 : undefined,
  };
  const look = [
    line.xml,
    fill.xml,
    shadow.xml,
    typeface && ['a:latin', 'a:ea', 'a:cs'].map(name => element(name, {typeface})),
  ];
  const warp = warpOf(type, props, box);
  const algn = ALIGNS[number(194, 1)] || 'ctr';
  const lines = wordsOf(props).replace(/[\r\n]+$/, '').split(/\r\n?|\n/);
  const own = element('a:rPr', attributes, look);
  const isShared = lines.length > 1 && own.length * lines.length > MAX_LOOKS;
  const paragraphs = lines.map(text =>
    element(
      'a:p',
      {},
      !isShared && element('a:pPr', {algn}),
      text
        ? element('a:r', {}, isShared ? element('a:rPr') : own, `<a:t>${utils.xmlEncode(text)}</a:t>`)
        : element('a:endParaRPr', isShared ? {} : {sz: size})
    )
  );
  return {
    looks: [none(), noLine()],
    text: element(
      'xdr:txBody',
      {},
      element(
        'a:bodyPr',
        {
          vert: is(13) ? `wordArtVert${is(15) ? 'Rtl' : ''}` : undefined,
          wrap: 'none',
          lIns: 0,
          tIns: 0,
          rIns: 0,
          bIns: 0,
          fromWordArt: 1,
        },
        warp.xml
      ),
      element('a:lstStyle', {}, isShared && element('a:lvl1pPr', {algn}, element('a:defRPr', attributes, look))),
      paragraphs
    ),
    isLost:
      fill.isLost ||
      line.isLost ||
      shadow.isLost ||
      warp.isLost ||
      // the old number is about how wide the letters are, and the new one is about their size
      Math.abs(space) > 0.001 ||
      (type > FLAT && type <= LAST_FLAT) ||
      (font !== undefined && !typeface),
  };
};

module.exports = {isWordArt, wordsOf, wordArtOf};
