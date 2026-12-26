// Where the shapes of a drawing are, for those that are kept as XML. Worksheet moves the places with its
// rows and columns, as it moves a picture (see ../../doc/move-images.js), and they are put in the XML when
// the file is written. A place is {tl, br, editAs}, as the range of a picture
const ANCHOR = /<(?:[\w-]+:)?(twoCell|oneCell)Anchor\b([^>]*)>/;
const FIELDS = {col: 'nativeCol', colOff: 'nativeColOff', row: 'nativeRow', rowOff: 'nativeRowOff'};
const NUMBERS = /(<(?:[\w-]+:)?(col|colOff|row|rowOff)(?:\s[^>]*)?>)\s*(-?\d+)\s*(?=<)/g;

// The content of the first <xdr:from> or <xdr:to>: a shape can have others inside
const cornerIn = (xml, name) => {
  const open = new RegExp(`<((?:[\\w-]+:)?)${name}>`).exec(xml);
  if (!open) return undefined;
  const start = open.index + open[0].length;
  const end = xml.indexOf(`</${open[1]}${name}>`, start);
  return end < 0 ? undefined : {start, end};
};

const readCorner = (xml, name) => {
  const at = cornerIn(xml, name);
  if (!at) return undefined;
  const corner = {nativeCol: 0, nativeColOff: 0, nativeRow: 0, nativeRowOff: 0};
  xml.slice(at.start, at.end).replace(NUMBERS, (_all, _tag, field, n) => (corner[FIELDS[field]] = +n));
  return corner;
};

// null for one that is not at a cell, and it stays
const readPlace = xml => {
  const [, kind, attributes] = ANCHOR.exec(xml) || [];
  const tl = kind && readCorner(xml, 'from');
  if (!tl) return null;
  if (kind === 'oneCell') return {tl, editAs: 'oneCell'};
  const [, editAs = 'twoCell'] = /\seditAs\s*=\s*["'](\w+)["']/.exec(attributes) || [];
  return {tl, br: readCorner(xml, 'to'), editAs};
};

const copyPlace = place => place && {...place, tl: {...place.tl}, ...(place.br && {br: {...place.br}})};

const writePlace = (xml, place) => {
  if (!place) return xml;
  let result = xml;
  [['from', place.tl], ['to', place.br]].forEach(([name, corner]) => {
    const at = corner && cornerIn(result, name);
    if (!at) return;
    const now = result
      .slice(at.start, at.end)
      .replace(NUMBERS, (_all, tag, field) => tag + corner[FIELDS[field]]);
    result = result.slice(0, at.start) + now + result.slice(at.end);
  });
  return result;
};

module.exports = {FIELDS, readPlace, copyPlace, writePlace};
