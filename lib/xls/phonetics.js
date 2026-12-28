// How to say a text, for Japanese: small letters over the others. ExcelJS has no place for them, so
// they go to `preserved`, as in ../xlsx/keep/cells.js
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const {SHARED} = require('../engine/types');
const {keyOf} = require('../xlsx/keep/cells');
const {element} = require('./xml');

const KINDS = ['halfwidthKatakana', 'fullwidthKatakana', 'Hiragana', 'noConversion'];
const ALIGNS = ['noControl', 'left', 'center', 'distributed'];
// what Excel writes in a sheet where nobody used them
const USUAL = 7;
// a file can say the same cells again and again
const MAX_STEPS = 1e7;

// a font has the number that it has in the file until the styles are written
const lookOf = (font, flags) =>
  element('phoneticPr', {fontId: font, type: KINDS[flags % 4], alignment: ALIGNS[Math.floor(flags / 4) % 4]});

// {texts, fonts, lost}: the `phonetics` of a workbook, and how many of them are not good
const phoneticsOf = (list, strings, styles) => {
  const texts = [];
  const fonts = {};
  const known = new Set();
  let lost = 0;
  list.forEach(([index, font, flags, text, ...parts]) => {
    const value = strings.getString(index);
    const {length} = strings.strings.get(index);
    // without any part, all of it is over all of the text
    const all = parts.length ? parts : [[0, 0, length]];
    const isGood = all.every(([first, from, count], i) => {
      const [next, start] = all[i + 1] || [text.length, length];
      return first <= next && next <= text.length && count > 0 && from + count <= start;
    });
    const key = keyOf(value);
    if (!isGood) lost++;
    if (!isGood || known.has(key)) return;
    known.add(key);
    const xml = all.map(([first, from, count], i) => {
      const part = text.slice(first, i + 1 < all.length ? all[i + 1][0] : undefined);
      const words = utils.xmlEncode(utils.escapeCodes(part));
      return element('rPh', {sb: from, eb: from + count}, `<t${/^\s|\n|\s$/.test(part) ? ' xml:space="preserve"' : ''}>${words}</t>`);
    });
    const own = styles.font(font);
    if (own) fonts[font] = own;
    texts.push({key, xml: xml.join('') + lookOf(own ? font : 0, flags)});
  });
  return {texts, fonts, lost};
};

// The first one of a list that goes up and is not less than a number
const placeOf = (list, number) => {
  let [from, to] = [0, list.length];
  while (from < to) {
    const middle = Math.floor((from + to) / 2);
    if (list[middle] < number) from = middle + 1;
    else to = middle;
  }
  return from;
};

// What a sheet says about them: {element, font, cells}, or undefined
const phoneticOf = ([font, flags, ...ranges], {rows, ends, cols, types}, styles) => {
  const cells = {};
  let steps = 0;
  for (let i = 0; i + 4 <= ranges.length && steps < MAX_STEPS; i += 4) {
    const [top, bottom, left, right] = ranges.slice(i, i + 4);
    for (let row = placeOf(rows, top + 1); row < rows.length && rows[row] <= bottom + 1; row++) {
      for (let at = row ? ends[row - 1] : 0; at < ends[row]; at++) {
        const col = cols[at];
        if (types[at] === SHARED && col > left && col <= right + 1) {
          cells[colCache.encodeAddress(rows[row], col)] = {ph: 1};
        }
        steps++;
      }
      steps++;
    }
  }
  const hasCells = Object.keys(cells).length > 0;
  if (!font && flags % 16 === USUAL && !hasCells) return undefined;
  const own = styles.font(font);
  return {element: lookOf(own ? font : 0, flags), font: own, cells: hasCells ? cells : undefined};
};

module.exports = {phoneticsOf, phoneticOf};
