// The colors of a workbook as #rrggbb: an .ods has no other ones
const THEME = [
  'FFFFFF',
  '000000',
  'EEECE1',
  '1F497D',
  '4F81BD',
  'C0504D',
  '9BBB59',
  '8064A2',
  '4BACC6',
  'F79646',
  '0000FF',
  '800080',
];
// the order of the colors in a file is another one than that of their numbers
const NAMES = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
];

const FIRST = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF'.split(' ');
const INDEXED = [
  ...FIRST,
  ...FIRST,
  ...(
    '800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF ' +
    '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 ' +
    '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'
  ).split(' '),
  // the text and the paper of the computer
  '000000',
  'FFFFFF',
];

const themeOf = themes => {
  const [text] = Object.values(themes || {}).filter(own => typeof own === 'string');
  if (!text) return THEME;
  return NAMES.map((name, i) => {
    const [, inside = ''] =
      new RegExp(`<(?:\\w+:)?${name}>([^]*?)</(?:\\w+:)?${name}>`).exec(text) || [];
    const [, rgb] = /(?:srgbClr[^>]*\bval|\blastClr)="([0-9a-f]{6})"/i.exec(inside) || [];
    return rgb || THEME[i];
  });
};

// A tint makes a color lighter or darker. ECMA-376, part 1, 18.8.19
const withTint = (rgb, tint) => {
  const [r, g, b] = [0, 2, 4].map(at => parseInt(rgb.slice(at, at + 2), 16) / 255);
  const [max, min] = [Math.max(r, g, b), Math.min(r, g, b)];
  const range = max - min;
  let light = (max + min) / 2;
  const saturation = range ? range / (light > 0.5 ? 2 - max - min : max + min) : 0;
  let hue = 0;
  if (range) {
    if (max === r) hue = ((g - b) / range) + (g < b ? 6 : 0);
    else if (max === g) hue = ((b - r) / range) + 2;
    else hue = ((r - g) / range) + 4;
  }
  light = tint < 0 ? light * (1 + tint) : (light * (1 - tint)) + tint;
  const top = light < 0.5 ? light * (1 + saturation) : light + saturation - (light * saturation);
  const bottom = (2 * light) - top;
  const part = at => {
    const place = ((at % 6) + 6) % 6;
    if (place < 1) return bottom + ((top - bottom) * place);
    if (place < 3) return top;
    return place < 4 ? bottom + ((top - bottom) * (4 - place)) : bottom;
  };
  return [hue + 2, hue, hue - 2]
    .map(at =>
      Math.round(part(at) * 255)
        .toString(16)
        .padStart(2, '0')
    )
    .join('');
};

// Gives a function that takes {argb}, {theme, tint} or {indexed}. Undefined for a color that says nothing
const colorsOf = themes => {
  let theme;
  return color => {
    if (!color) return undefined;
    let rgb;
    if (typeof color.argb === 'string') [rgb] = /[0-9a-f]{6}$/i.exec(color.argb) || [];
    else if (color.theme !== undefined) rgb = (theme || (theme = themeOf(themes)))[color.theme];
    else if (color.indexed !== undefined) rgb = INDEXED[color.indexed];
    if (!rgb) return undefined;
    return `#${(color.tint ? withTint(rgb, color.tint) : rgb).toLowerCase()}`;
  };
};

module.exports = {colorsOf};
