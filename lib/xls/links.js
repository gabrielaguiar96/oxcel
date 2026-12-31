// The links of an .xls to other workbooks, and to the data of other programs. An .xlsx has a part for
// each of them, and its formulas say which one it is: [1]Sheet1!A1. Nothing here opens them
/* eslint-disable no-bitwise */
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const {element} = require('./xml');

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PATH = `${RELATIONSHIPS}/externalLinkPath`;
const OLE = `${RELATIONSHIPS}/oleObject`;
const FOLDER = 'http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath';
const CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';
const START = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = {xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'};
// what Excel 2007 does not know
const LATER = {
  'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  'xmlns:x14': 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
};

// for a workbook that is not known. The target has to be something
const MISSING = {Type: `${FOLDER}/xlPathMissing`, Target: 'unknown'};

// the characters that a file may have in the place of a folder
const FOLDERS = {
  '\u0006': `${FOLDER}/xlStartup`,
  '\u0007': `${FOLDER}/xlAlternateStartup`,
  '\u0008': `${FOLDER}/xlLibrary`,
};

/* eslint-disable no-control-regex */
// a space or a % in an address. Excel leaves the other letters as they are
const encode = text => text.replace(/[\0-\x20%#"<>^`{|}]/g, c => `%${c.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')}`);

// Where the workbook is, as an .xlsx says it: {Type, Target}. MS-XLS 2.5.277
const targetOf = path => {
  // LibreOffice writes only \u0002 if the workbook is on a page
  const known = path.replace(/\u0005[^]/, '\u0005');
  if (!/[^\0-\x1f]/.test(known) || /^[\0\x02-\x1f]|[\0\t-\x1f]/.test(known)) return MISSING;
  if (path[0] !== '\u0001') return {Type: PATH, Target: encode(path)};
  // A page, and how long its address is. It may come after the folder of a copy that a browser made
  const page = path.indexOf('\u0005');
  if (page > 0) {
    // it may have codes already
    const address = path.slice(page + 2).replace(/\\/g, '/').replace(/\u0003/g, () => '/');
    const Target = address.replace(/%[\da-f]{2}|[^%]+|%/gi, part => (/^%./.test(part) ? part : encode(part)));
    return address ? {Type: PATH, Target} : MISSING;
  }
  const [, kind] = path;
  const rest = path.slice(2);
  // a folder, and the one above
  const join = (text, separator) =>
    encode(text.replace(/\u0004/g, () => `..${separator}`).replace(/\u0003/g, () => separator));
  if (FOLDERS[kind]) return {Type: FOLDERS[kind], Target: join(rest, '/')};
  if (kind === '\u0001') {
    const [volume] = rest;
    const folders = join(rest.slice(1), '\\');
    return {Type: PATH, Target: volume === '@' ? `file:///\\\\${folders}` : `file:///${volume}:\\${folders}`};
  }
  // from the root of the same volume, or from the folder of this file
  return {Type: PATH, Target: kind === '\u0002' ? `/${join(rest, '/')}` : join(path.slice(1), '/')};
};

// a text with what XML does not have, or with something that looks like the code of a character
const textOf = text =>
  text
    .replace(/_(?=x[\da-f]{4}_)/gi, '_x005F_')
    .replace(/[\0-\x08\x0b-\x1f\ufffe\uffff]/g, c => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`);

// {t, text} of a value: a number, a text, a boolean or an error in a list
const valueOf = value => {
  if (Array.isArray(value)) return {t: 'e', text: value[0]};
  if (typeof value === 'string') return {t: 'str', text: textOf(value)};
  if (typeof value === 'boolean') return {t: 'b', text: value ? 1 : 0};
  return {text: value};
};
/* eslint-enable no-control-regex */
const inside = text => utils.xmlEncode(String(text));

// The values that Excel had from a sheet. Each row and each sheet is there once, in order
const dataOf = data => {
  const sheets = new Map();
  data.forEach(([sheet, hasError, ...parts]) => {
    const known = sheets.get(sheet) || {rows: new Map()};
    known.hasError = known.hasError || hasError;
    sheets.set(sheet, known);
    parts.forEach(([row, first, values]) => {
      if (!known.rows.has(row)) known.rows.set(row, new Map());
      const cells = known.rows.get(row);
      values.forEach((value, i) => value !== null && cells.set(first + i, value));
    });
  });
  const inOrder = map => Array.from(map).sort(([a], [b]) => a - b);
  return inOrder(sheets).map(([sheetId, {rows, hasError}]) =>
    element(
      'sheetData',
      {sheetId, refreshError: hasError ? 1 : undefined},
      inOrder(rows).map(([row, cells]) =>
        element(
          'row',
          {r: row + 1},
          inOrder(cells).map(([col, value]) => {
            const {t, text} = valueOf(value);
            return element('cell', {r: `${colCache.n2l(col + 1)}${row + 1}`, t}, `<v>${inside(text)}</v>`);
          })
        )
      )
    )
  );
};

const bookOf = ([, , sheets, names, data]) => {
  const group = (tag, children) => children.length > 0 && element(tag, {}, children);
  const seen = new Set();
  return element(
    'externalBook',
    {'xmlns:r': RELATIONSHIPS, 'r:id': 'rId1'},
    group('sheetNames', sheets.map(val => element('sheetName', {val}))),
    group(
      'definedNames',
      names
        .filter(([name, scope]) => {
          const key = `${scope} ${name.toLowerCase()}`;
          return name && scope <= sheets.length && !seen.has(key) && seen.add(key);
        })
        .map(([name, scope, formula]) =>
          element('definedName', {
            name,
            refersTo: formula === null ? undefined : `=${formula}`,
            sheetId: scope ? scope - 1 : undefined,
          })
        )
    ),
    group('sheetDataSet', dataOf(data))
  );
};

// the last values of an item: a list, row by row
const VALUE_TYPES = {undefined: 'n', str: 'str', b: 'b', e: 'e'};
const valuesOf = (tag, rows, cols, values) =>
  values &&
  element(
    tag,
    {rows, cols},
    values.map(value => {
      if (value === null) return element('value', {t: 'nil'}, '<val></val>');
      const {t, text} = valueOf(value);
      return element('value', {t: VALUE_TYPES[t]}, `<val>${inside(text)}</val>`);
    })
  );

// A document of another program: its kind and its place. Only Excel 2010 and later have the values
const documentOf = ([path, , , names]) => {
  const items = names.map(([name, flags, rows, cols, values]) => {
    const about = {
      name,
      icon: flags & 0x8000 ? 1 : undefined,
      advise: flags & 2 ? 1 : undefined,
      preferPic: flags & 4 ? 1 : undefined,
    };
    const item = element('oleItem', about);
    if (!values) return item;
    const later = element('x14:oleItem', about, valuesOf('x14:values', rows, cols, values));
    return element(
      'mc:AlternateContent',
      LATER,
      element('mc:Choice', {Requires: 'x14'}, later),
      element('mc:Fallback', {}, item)
    );
  });
  const [progId] = path.split('\u0003');
  return element('oleLink', {'xmlns:r': RELATIONSHIPS, 'r:id': 'rId1', progId}, items.length > 0 && element('oleItems', {}, items));
};
const documentTargetOf = path => {
  const place = path.slice(path.indexOf('\u0003') + 1).replace(/\u0003/g, () => '\\'); // eslint-disable-line no-control-regex
  // eslint-disable-next-line no-control-regex
  if (!place || /[\0-\x1f]/.test(place)) return {Type: OLE, Target: MISSING.Target};
  return {Type: OLE, Target: /^(?:[a-z]:|\\\\)/i.test(place) ? `file:///${encode(place)}` : encode(place)};
};

// Excel sees no difference between KRDMA.SON and krdma.SON, and repairs an .xlsx that has both. The formulas find
// the first one
const itemsOf = names => {
  const seen = new Set();
  return names.filter(([name]) => !seen.has(name.toLowerCase()) && seen.add(name.toLowerCase()));
};

const programOf = ([path, , , names]) => {
  const [ddeService, ddeTopic] = path.split('\u0003');
  const items = itemsOf(names).map(([name, flags, rows, cols, values]) =>
    element(
      'ddeItem',
      {name, ole: flags & 8 && name === 'StdDocumentName' ? 1 : undefined, advise: flags & 2 ? 1 : undefined, preferPic: flags & 4 ? 1 : undefined},
      valuesOf('values', rows, cols, values)
    )
  );
  return element('ddeLink', {ddeService, ddeTopic}, items.length > 0 && element('ddeItems', {}, items));
};

const BOOK = 0;
const DOCUMENT = 2;

// What an object of a sheet links to, as {link, program, isAutomatic}. `text` is [1]!'name', and `item`
// the number of the name. Undefined if it is not a document, or if it is only a part of one: in an .xlsx
// the name has to be ', that is all of it. MS-OI29500 says so
const documentIn = (list, [text, item]) => {
  const [, number] = /^\[(\d+)\]!/.exec(text) || [];
  const [path, kind, , names] = list[number - 1] || [];
  const [name, flags] = (kind === DOCUMENT && names[item - 1]) || [];
  if (name !== '\'') return undefined;
  return {link: text, program: path.split('\u0003')[0], isAutomatic: !!(flags & 2)};
};

// Excel repairs an .xlsx with a formula about the workbook sales[1].xls. A browser gives such a name to its copy of a
// file, and then Excel calls it sales(1).xls
const BRACKETS = /(?:\[|\]|%5[bd])(?=[^/\\]*$)/gi;
const nameOf = target => target.replace(BRACKETS, sign => (/^(?:\[|%5b)$/i.test(sign) ? '(' : ')'));

// The parts, and what is not in them. All the parts are there, for the formulas use their place in the list
const linksOf = list => {
  const notRead = [];
  const parts = list.map((link, i) => {
    const [path, kind] = link;
    const number = i + 1;
    let data;
    let target;
    if (kind === BOOK) {
      target = targetOf(path);
      const Target = nameOf(target.Target);
      if (Target !== target.Target) {
        target = {...target, Target};
        notRead.push(['externalNames', 1]);
      }
      data = bookOf(link);
    } else if (kind === DOCUMENT) {
      target = documentTargetOf(path);
      data = documentOf(link);
    } else data = programOf(link);
    if (target && target.Target === MISSING.Target) notRead.push(['externalPlaces', 1]);
    return {
      name: `xl/externalLinks/externalLink${number}.xml`,
      contentType: CONTENT_TYPE,
      data: Buffer.from(START + element('externalLink', MAIN, data)),
      rels: target ? [{Id: 'rId1', ...target, TargetMode: 'External'}] : [],
    };
  });
  return {parts, notRead};
};

// The place of a range in another workbook, that a pivot table uses: {sheet, target}. The sheet is after the
// name of the file, that has brackets: \u0001[Sales.xls]Sheet1
/* eslint-disable-next-line no-control-regex */
const PLACE = /^([^]*)\[([^[\]]+)\]([^[\]\\/\u0003]*)$/;
const rangeOf = file => {
  const [, folder, name, sheet] = PLACE.exec(file) || [];
  return {sheet, target: targetOf(name === undefined ? file : folder + name)};
};

const isKnown = target => target !== MISSING;

module.exports = {linksOf, documentIn, rangeOf, isKnown};
