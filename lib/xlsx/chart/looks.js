// The colors, lines and texts of a chart. What the user does not say is as in a new chart of Excel
const lazy = require('../../utils/lazy')({
  Xml: () => require('./xml'),
  ChartOptions: () => require('../../doc/chart-options'),
});

// in EMU
const POINT = 12700;

// the colors of the theme by their number in a cell
const THEME = ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];

const part = value => Math.round(value * 100000);

// How Excel changes the six colors of the theme for the next series: [lumMod, lumOff]
const SHADES = [[], [0.6], [0.8, 0.2], [0.8], [0.6, 0.4], [0.5], [0.7, 0.3], [0.7], [0.5, 0.5]];

const themeColor = (name, [mod, off] = [], alpha) =>
  lazy.Xml.element(
    'a:schemeClr',
    {val: name},
    mod !== undefined && lazy.Xml.element('a:lumMod', {val: part(mod)}),
    off !== undefined && lazy.Xml.element('a:lumOff', {val: part(off)}),
    alpha !== undefined && lazy.Xml.element('a:alpha', {val: part(alpha)})
  );

// of a color of the user, or the XML of one of these
const colorXml = color => {
  if (typeof color === 'string') return color;
  const {argb, theme, tint} = color;
  if (argb) {
    const alpha = parseInt(argb.slice(0, 2), 16);
    // Excel takes no notice of it in a cell, and many write 00
    const isClear = alpha > 0 && alpha < 255;
    return lazy.Xml.element('a:srgbClr', {val: argb.slice(2)}, isClear && lazy.Xml.element('a:alpha', {val: part(alpha / 255)}));
  }
  if (!tint) return themeColor(THEME[theme]);
  return themeColor(THEME[theme], tint < 0 ? [1 + tint] : [1 - tint, tint]);
};

const autoColor = (index, alpha) =>
  themeColor(`accent${(index % 6) + 1}`, SHADES[Math.floor(index / 6) % SHADES.length], alpha);

const TEXT = themeColor('tx1', [0.65, 0.35]);
const GRID = themeColor('tx1', [0.15, 0.85]);
const WHITE = themeColor('bg1');

const fillXml = color => (color ? lazy.Xml.element('a:solidFill', {}, colorXml(color)) : lazy.Xml.element('a:noFill'));

// `usual` has what `line` does not say: {color, width, isRound}. `false` is no line
const lineXml = (line, usual = {}) => {
  if (line === false) return lazy.Xml.element('a:ln', {}, lazy.Xml.element('a:noFill'));
  const {color, width, dash} = {...usual, ...line};
  return lazy.Xml.element(
    'a:ln',
    {w: width === undefined ? undefined : Math.round(width * POINT), cap: usual.isRound ? 'rnd' : undefined},
    fillXml(color),
    dash && dash !== 'solid' && lazy.Xml.element('a:prstDash', {val: lazy.ChartOptions.DASHES[dash]}),
    lazy.Xml.element('a:round')
  );
};

const shapeXml = (fill, line) => lazy.Xml.c('spPr', fill, line);

const UNDERLINES = {true: 'sng', single: 'sng', singleAccounting: 'sng', double: 'dbl', doubleAccounting: 'dbl', false: 'none', none: 'none'};

// the properties of a text: a:defRPr, or a:rPr for a part of it
const fontXml = (font, tag = 'a:defRPr', attributes = {}) => {
  const {name, size, color, bold, italic, underline, strike} = font;
  const flag = is => (is === undefined ? undefined : Number(is));
  return lazy.Xml.element(
    tag,
    {
      ...attributes,
      sz: size === undefined ? undefined : Math.round(size * 100),
      b: flag(bold),
      i: flag(italic),
      u: underline === undefined ? undefined : UNDERLINES[underline] || 'sng',
      strike: strike === undefined ? undefined : ['noStrike', 'sngStrike'][Number(strike)],
    },
    color && fillXml(color),
    name && [lazy.Xml.element('a:latin', {typeface: name}), lazy.Xml.element('a:ea', {typeface: name}), lazy.Xml.element('a:cs', {typeface: name})]
  );
};

const bodyXml = rotation =>
  lazy.Xml.element('a:bodyPr', rotation === undefined ? {} : {rot: Math.round(rotation * -60000), vert: 'horz'});

// how all of a text looks. `rotation` is in degrees, and up is more than 0
const textXml = (font, rotation) =>
  lazy.Xml.c(
    'txPr',
    bodyXml(rotation),
    lazy.Xml.element('a:lstStyle'),
    lazy.Xml.element('a:p', {}, lazy.Xml.element('a:pPr', {}, fontXml(font)), lazy.Xml.element('a:endParaRPr', {lang: 'en-US'}))
  );

module.exports = {TEXT, GRID, WHITE, autoColor, fillXml, lineXml, shapeXml, fontXml, bodyXml, textXml};
