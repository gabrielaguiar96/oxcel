// The sheets of a file and whether it has macros, without its cells
const JSZip = require('jszip');
const zip = require('../engine/zip');
const {checkInflated, checkSizes, isLimit} = require('../engine/limits');
const {Refusal} = require('../engine/types');
const Xls = require('../xls');
const Workbook = require('../doc/workbook');
const {usualNames} = require('../xlsx/part-names');

const RELS = 'xl/_rels/workbook.xml.rels';
const TYPES = '[Content_Types].xml';
// what says which sheets there are
const BOOK = ['_rels/.rels', 'xl/workbook.xml', RELS, TYPES];
// as in lib/xlsx/xlsx.js
const SHEET = /xl\/worksheets\/sheet\d+[.]xml/;
const STATES = ['visible', 'hidden', 'veryHidden'];

// for `zip.build`. Nobody looks at the crc
const entryOf = (name, data) => ({name, method: 0, crc: 0, size: data.length, data: [data]});
// a sheet that has only a text
const sheetWith = (name, text) => {
  const row = `<row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c></row>`;
  const xml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${row}</sheetData></worksheet>`;
  return entryOf(name, Buffer.from(xml));
};
// Short, because it takes the place of another one
const EMPTY = Buffer.from('<worksheet/>');

// {names, get, entryFor, entries}. `get` gives the bytes of a part, and `entryFor` its entry as it is. A
// zip that is unusual has no `entries`
const open = async bytes => {
  try {
    const entries = zip.list(bytes, true).map(entry => ({...entry, data: [entry.data]}));
    const byName = new Map(entries.map(entry => [entry.name, entry]));
    const get = async name => {
      const {size, data: [data], ...entry} = byName.get(name);
      checkSizes([size], data.length);
      return zip.unpack({...entry, size, data});
    };
    return {names: [...byName.keys()], get, entryFor: name => byName.get(name), entries};
  } catch (error) {
    if (!(error instanceof Refusal)) throw error;
  }
  const {files} = await JSZip.loadAsync(bytes);
  const get = async name => {
    const entry = files[name] || files[`/${name}`];
    await checkInflated(entry);
    return entry.async('nodebuffer');
  };
  const names = Object.keys(files).filter(name => !files[name].dir).map(name => name.replace(/^\//, ''));
  return {names, get, entryFor: async name => entryOf(name, await get(name))};
};

// The names that Excel looks for are in two parts. An attacker may write them in UTF-16, or with the
// numbers of the letters
const hasMacros = (names, parts) => {
  const text = parts
    .map(part => part.toString('latin1'))
    .join()
    .replace(/\0/g, '')
    .replace(/&#(x?)([0-9a-f]{1,8});/gi, (all, hex, digits) => String.fromCharCode(parseInt(digits, hex ? 16 : 10)));
  return (
    names.some(name => /vbaProject[^/]*\.bin$|(^|\/)macrosheets\//i.test(name)) ||
    /ms-office\.vbaProject|relationships\/vbaProject|ms-excel\.(intl)?macrosheet|relationships\/xl(Intl)?Macrosheet/i.test(text)
  );
};

const ofXlsx = async bytes => {
  const {names, get, entryFor, entries} = await open(bytes);
  // The ordinary read of the same file where each sheet has only the number of its part. So the sheets, what
  // is damaged and the errors are the same. All names here are those of the file
  const plan = await usualNames(names, get);
  const usual = name => (plan && plan.names.get(name)) || name;
  const book = await Promise.all(names.filter(name => BOOK.includes(usual(name))).map(entryFor));
  const parts = names.filter(name => SHEET.test(usual(name)));
  const workbook = new Workbook();
  await workbook.xlsx.load(zip.build([...book, ...parts.map((name, i) => sheetWith(name, i))]));
  const {worksheets, warnings} = workbook;
  if (!worksheets.length) throw noSheets(warnings);
  const sheets = worksheets.map(sheet => ({id: sheet.id, name: sheet.name, state: sheet.state, part: parts[sheet.getCell('A1').value]}));

  const texts = names.filter(name => [RELS, TYPES].includes(usual(name))).map(async name => {
    try {
      return await get(name);
    } catch (error) {
      if (isLimit(error)) throw error;
      // damaged, and the workbook opened without it
      return Buffer.alloc(0);
    }
  });
  return {
    sheets,
    hasMacros: hasMacros(names, await Promise.all(texts)),
    // The file, where the other sheets are empty. It changes `bytes`
    only(wanted) {
      const others = new Set(sheets.map(({part}) => part));
      wanted.forEach(({part}) => others.delete(part));
      if (!entries || !others.size) return {bytes};
      if (zip.replace(bytes, others, EMPTY)) return {bytes};
      // one of them has only some bytes, so it is damaged
      return {bytes: zip.build(entries.map(entry => (others.has(entry.name) ? entryOf(entry.name, EMPTY) : entry)))};
    },
  };
};

const ofXls = async bytes => {
  const {sheets, hasMacros: has} = await Xls.sheetsOf(bytes);
  return {
    sheets: sheets.map(({name, state, index}, i) => ({id: i + 1, name, state: STATES[state] || STATES[0], index})),
    hasMacros: has,
    only: wanted => ({bytes, only: wanted.map(({index}) => index)}),
  };
};

// The error for a file without worksheets
const noSheets = (warnings = []) => {
  const {message} = warnings.find(({feature, worksheet}) => feature === 'parts' && worksheet !== undefined) || {};
  // a document of Word is a zip too
  return new Error(`The file has no worksheet${message ? `. ${message}` : ''}`);
};

const sheetsOf = bytes => (Xls.isXls(bytes) ? ofXls(bytes) : ofXlsx(bytes));

// Of `sheets`, those with these names or places. The first place is 1
const choose = (sheets, wanted) => {
  if (!wanted) return sheets;
  const isWanted = (sheet, i, item) => (typeof item === 'number' ? item === i + 1 : item === sheet.name);
  const missing = wanted.find(item => !sheets.some((sheet, i) => isWanted(sheet, i, item)));
  if (missing !== undefined) {
    const which = typeof missing === 'number' ? `number ${missing}` : `"${missing}"`;
    throw Object.assign(new Error(`The file has no sheet ${which}`), {code: 'OXCEL_NO_SHEET'});
  }
  return sheets.filter((sheet, i) => wanted.some(item => isWanted(sheet, i, item)));
};

module.exports = {sheetsOf, noSheets, choose};
