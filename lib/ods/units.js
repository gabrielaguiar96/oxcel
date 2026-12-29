// The lengths of an .ods, like 2.5cm. In Excel a point is 1/72 of an inch, and a pixel 1/96
const POINTS = {in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pt: 1, pc: 12, px: 0.75};
const LENGTH = /^\s*(-?(?:\d+\.?\d*|\.\d+))\s*(in|cm|mm|pt|pc|px)\s*$/;

// undefined if there is none
const toPoints = text => {
  const [, value, unit] = LENGTH.exec(text || '') || [];
  return unit ? +value * POINTS[unit] : undefined;
};
const scaled = by => text => {
  const points = toPoints(text);
  return points === undefined ? undefined : points * by;
};
const toPixels = scaled(96 / 72);
const toInches = scaled(1 / 72);
const toEmu = text => Math.round((toPoints(text) || 0) * 12700);

const round = (value, digits) => +value.toFixed(digits);
const inches = value => `${round(value, 4)}in`;
const points = value => `${round(value, 3)}pt`;

// a digit of the default font has 7 pixels
const DIGIT = 7;
const toWidth = text => {
  const pixels = toPixels(text);
  return pixels === undefined ? undefined : round(pixels / DIGIT, 3);
};
const ofWidth = width => inches((width * DIGIT) / 96);

// the sets of icons that both an .ods and an .xlsx have
const ICONS = new Set(
  (
    '3Arrows 3ArrowsGray 3Flags 3TrafficLights1 3TrafficLights2 3Signs 3Symbols 3Symbols2 3Stars 3Triangles ' +
    '4Arrows 4ArrowsGray 4RedToBlack 4Rating 4TrafficLights 5Arrows 5ArrowsGray 5Rating 5Quarters 5Boxes'
  ).split(' ')
);

const isTrue = value => value === 'true';

module.exports = {
  toPoints,
  toPixels,
  toInches,
  toEmu,
  toWidth,
  ofWidth,
  inches,
  points,
  round,
  isTrue,
  ICONS,
};
