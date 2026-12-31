// What a file says about cells, rows and texts, and the model does not have:
//  cells      {address: {cm, vm, ph, own, value}}: the numbers of a cell in the metadata of the workbook.
//             A dynamic array and a picture in a cell are these. `own` and `value` are of the cell as it
//             was, for another value has no metadata
//  rows       {number: {ph, thickTop, thickBot}}
//  phonetics  [{key, xml}]: how to read a text aloud, in East Asian languages
const lazy = require('../../utils/lazy')({
  Hash: () => require('./hash'),
  Values: () => require('./values'),
  Moves: () => require('./moves'),
});

const isTrue = value => value === '1' || value === 'true';

const ROW = /\s(ph|thickTop|thickBot)\s*=\s*["']([^"'<>]*)/g;

// the attributes of a <row> that the model does not have, or undefined
const rowExtras = tag => {
  let extras;
  if (!tag.includes('ph') && !tag.includes('thick')) return extras;
  ROW.lastIndex = 0;
  for (let match = ROW.exec(tag); match; match = ROW.exec(tag)) {
    if (isTrue(match[2])) extras = {...extras, [match[1]]: 1};
  }
  return extras;
};

// of a sheet that an engine has read, or of the text of one
const readRows = ({sheet, text}) => {
  const rows = {};
  const add = (number, tag) => {
    const extras = rowExtras(tag);
    if (extras) rows[number] = extras;
  };
  if (sheet) {
    const {rows: places, texts} = sheet.attributes;
    for (let i = 0; i < places.length; i++) add(sheet.rows[places[i]], texts.get(i));
  } else if (text && /\s(?:ph|thickTop|thickBot)\s*=/.test(text)) {
    (text.match(/<row\s[^<>]*>/g) || []).forEach(tag => {
      const [, number] = /\sr\s*=\s*["'](\d+)/.exec(tag) || [];
      if (number) add(+number, tag);
    });
  }
  return Object.keys(rows).length ? rows : undefined;
};

const LESS = 60;
const MORE = 62;

// Looks only at the places with these attributes, for a sheet is long and few cells have one. `bytes`
// is the XML of the sheet
const readCells = (bytes, names) => {
  const cells = {};
  names.forEach(name => {
    const needle = ` ${name}="`;
    let last = -1;
    for (let at = bytes.indexOf(needle); at >= 0; at = bytes.indexOf(needle, at + 1)) {
      let from = at;
      while (from > last && bytes[from] !== LESS && bytes[from] !== MORE) from--;
      last = at;
      // in a <c> or in an <x:c>, not in a text
      if (bytes[from] === LESS && /^<(?:[\w.-]{1,20}:)?c\s/.test(bytes.latin1Slice(from, from + 25))) {
        const end = bytes.indexOf('>', at);
        const tag = end - from < 1000 ? bytes.latin1Slice(from, end) : '';
        const [, address] = /\sr\s*=\s*["']([A-Z]{1,3}\d{1,7})["']/.exec(tag) || [];
        const [, value] = new RegExp(`\\s${name}="(\\d{1,9}|true)"`).exec(tag) || [];
        if (address && value && value !== '0')
          cells[address] = {...cells[address], [name]: value === 'true' ? 1 : +value};
      }
    }
  });
  return Object.keys(cells).length ? cells : undefined;
};

const keyOf = value => (value && value.richText ? `r${JSON.stringify(value.richText)}` : `s${value}`);

// `getString(index)` gives the text as the model has it
const readPhonetics = (xml, getString) => {
  const phonetics = [];
  const known = new Set();
  const ends = /<si\s*\/>|<\/si>/g;
  let from = 0;
  for (let i = 0, match = ends.exec(xml); match; i++, match = ends.exec(xml)) {
    const text = xml.slice(from, match.index);
    from = ends.lastIndex;
    const at = text.search(/<rPh[\s>]/);
    if (at >= 0) {
      const key = keyOf(getString(i));
      // the model has only one of two texts that are the same
      if (!known.has(key)) phonetics.push({key, xml: text.slice(at)});
      known.add(key);
    }
  }
  return phonetics;
};

const printsOf = value => {
  const formula = value && typeof value === 'object' && (value.formula || value.sharedFormula);
  const text = lazy.Values.valueText(value);
  // a formula that fills one cell now had a number that says how many
  return {own: lazy.Hash.hash(formula ? `${value.isDynamic ? '#' : ''}=${formula}` : text), value: lazy.Hash.hash(text)};
};

// Remembers the values of the cells of a file that was read now
const printCells = workbook => {
  if (!workbook._preserved) return;
  workbook.worksheets.forEach(worksheet => {
    const {cells} = worksheet._preserved || {};
    Object.keys(cells || {}).forEach(address => {
      const cell = worksheet.findCell(address);
      if (cell) Object.assign(cells[address], printsOf(cell.value));
      else delete cells[address];
    });
  });
};

// The cells that still have their value: a Map of address => attributes. `metadata` says
// what the numbers mean, and is undefined if they mean nothing in the new file
const followCells = (cells, worksheet, moves, metadata) => {
  const result = new Map();
  // a number may be past the end of its list
  const has = (kind, number) => !!number && !!metadata && (!metadata.isOpen || number <= metadata.countOf(kind));
  Object.keys(cells || {}).forEach(address => {
    const {cm, vm, ph, own, value} = cells[address];
    const now = lazy.Moves.moveReference(address, moves);
    const cell = now && worksheet.findCell(now);
    if (!cell) return;
    const prints = printsOf(cell.value);
    const extras = {};
    if (has('cellMetadata', cm) && prints.own === own) extras.cm = cm;
    if (has('valueMetadata', vm) && prints.value === value) extras.vm = vm;
    if (ph) extras.ph = ph;
    if (!Object.keys(extras).length) return;
    // the engines write the XML of a cell that has one of these
    cell._value; // eslint-disable-line no-unused-expressions
    result.set(now, extras);
  });
  return result;
};

const followRows = (rows, moves) => {
  const result = new Map();
  Object.keys(rows || {}).forEach(number => {
    const now = lazy.Moves.moveReference(`${number}:${number}`, moves);
    if (now) result.set(+now.split(':')[0], rows[number]);
  });
  return result;
};

const PHONETIC_FONT = /(<phoneticPr\b[^<>]*\sfontId=)"(\d+)"/;

// A function that puts the phonetic texts in the XML of a shared string. It is called after the first
// style is known: the first font of a workbook is its default, and that is not one of these
const phoneticsOf = ({texts, fonts}, styles) => {
  const byKey = new Map(texts.map(({key, xml}) => [key, xml]));
  const fontId = id => (styles && fonts[id] ? styles.addFont(fonts[id]) : 0);
  return (value, xml) => {
    const more = byKey.get(keyOf(value));
    if (!more) return undefined;
    const own = more.replace(PHONETIC_FONT, (_all, start, id) => `${start}"${fontId(id)}"`);
    return xml.replace(/<\/si>$/, () => `${own}</si>`);
  };
};

module.exports = {readRows, readCells, readPhonetics, keyOf, printCells, followCells, followRows, phoneticsOf};
