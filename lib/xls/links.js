// The links of an .xls to other workbooks, and to the data of other programs. An .xlsx has a part for
// each of them, and its formulas say which one it is: [1]Sheet1!A1. Nothing here opens them
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const {element} = require('./xml');

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PATH = `${RELATIONSHIPS}/externalLinkPath`;
const FOLDER = 'http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath';
const CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';
const START = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = {xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'};

// the characters that a file may have in the place of a folder
const URL = '\u0005';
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
  if (path[0] !== '\u0001') return {Type: PATH, Target: encode(path)};
  const [, kind] = path;
  const rest = path.slice(2);
  // a folder, and the one above
  const join = (text, separator) =>
    encode(text.replace(/\u0004/g, () => `..${separator}`).replace(/\u0003/g, () => separator));
  if (kind === URL) {
    // it may have codes already
    const address = rest.slice(1).replace(/\\/g, '/');
    const Target = address.replace(/%[\da-f]{2}|[^%]+|%/gi, part => (/^%./.test(part) ? part : encode(part)));
    return {Type: PATH, Target};
  }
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

const VALUE_TYPES = {undefined: 'n', str: 'str', b: 'b', e: 'e'};
const programOf = ([path, , , names]) => {
  const [ddeService, ddeTopic] = path.split('\u0003');
  const items = names.map(([name, flags, rows, cols, values]) =>
    element(
      'ddeItem',
      {name, ole: flags & 8 ? 1 : undefined, advise: flags & 2 ? 1 : undefined, preferPic: flags & 4 ? 1 : undefined}, // eslint-disable-line no-bitwise
      values &&
        element(
          'values',
          {rows, cols},
          values.map(value => {
            if (value === null) return element('value', {t: 'nil'}, '<val></val>');
            const {t, text} = valueOf(value);
            return element('value', {t: VALUE_TYPES[t]}, `<val>${inside(text)}</val>`);
          })
        )
    )
  );
  return element('ddeLink', {ddeService, ddeTopic}, items.length > 0 && element('ddeItems', {}, items));
};

// The parts. All of them are there, for the formulas use their place in the list
module.exports = list =>
  list.map((link, i) => {
    const [path, isProgram] = link;
    const number = i + 1;
    return {
      name: `xl/externalLinks/externalLink${number}.xml`,
      contentType: CONTENT_TYPE,
      data: Buffer.from(START + element('externalLink', MAIN, isProgram ? programOf(link) : bookOf(link))),
      rels: isProgram ? [] : [{Id: 'rId1', ...targetOf(path), TargetMode: 'External'}],
    };
  });
