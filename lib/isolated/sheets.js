// The sheets of a file and whether it has macros, without its cells
const zip = require('../engine/zip');
const ZipReader = require('../utils/zip-reader');
const {checkSizes, isLimit} = require('../engine/limits');
const {Refusal} = require('../engine/types');
const {checkEnd} = require('../utils/cut-zip');
const Xls = require('../xls');
const Xlsb = require('../xlsb');
const Ods = require('../ods');
const Workbook = require('../doc/workbook');
const {Damage} = require('../xlsx/damage');
const {usualNames, withSlashes, keyOf, readRels} = require('../xlsx/part-names');
const {resolveTarget} = require('../xlsx/targets');

const MAIN = 'xl/workbook.xml';
const RELS = 'xl/_rels/workbook.xml.rels';
const TYPES = '[Content_Types].xml';
// what says which sheets there are
const BOOK = ['_rels/.rels', MAIN, RELS, TYPES];
// as in lib/xlsx/xlsx.js
const SHEET = /xl\/worksheets\/sheet\d+[.]xml/;
const STATES = ['visible', 'hidden', 'veryHidden'];
// the kinds of an .xls
const XLS_TYPES = ['worksheet', 'macrosheet', 'chartsheet', 'dialogsheet'];
const WORDS = {chartsheet: 'a chart sheet', dialogsheet: 'a dialog sheet', macrosheet: 'a sheet of Excel 4.0 macros'};

// for `zip.build`. Nobody looks at a crc that is zero
const entryOf = (name, data) => ({name, method: 0, crc: 0, size: data.length, data: [data]});
// a sheet that has only a text
const sheetWith = (name, text) => {
  const row = `<row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c></row>`;
  const xml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${row}</sheetData></worksheet>`;
  return entryOf(name, Buffer.from(xml));
};
const OTHERS = /\/(?:chartsheet|dialogsheet|xl(?:Intl)?Macrosheet)$/;
// A sheet that is no worksheet, for a reader that only looks if it is there
const OTHER = Buffer.from('<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>');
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
  checkEnd(bytes);
  const {files} = await ZipReader.load(bytes);
  const get = name => (files[name] || files[`/${name}`]).async('nodebuffer');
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
    names.some(name => /vbaProject[^/\\]*\.bin$|(^|[/\\])macrosheets[/\\]/i.test(name)) ||
    /ms-office\.vbaProject|relationships\/vbaProject|ms-excel\.(intl)?macrosheet|relationships\/xl(Intl)?Macrosheet/i.test(text)
  );
};

// All the sheets in the order of the file. `after` has the ids of the worksheets before one of `others`
const inOrder = (worksheets, others) => {
  const list = worksheets.slice();
  others.forEach(({after, kind = 'chartsheet', id, name = '', state}) => {
    let at = 0;
    list.forEach((sheet, i) => {
      if (sheet.type ? at === i : after.includes(sheet.id)) at = i + 1;
    });
    list.splice(at, 0, {id, name, state: state || STATES[0], type: kind});
  });
  return list;
};

const ofXlsx = async bytes => {
  const {names, get, entryFor, entries} = await open(bytes);
  // The ordinary read of the same file where each sheet has only the number of its part. So the sheets, what
  // is damaged and the errors are the same. All names here are those of the file
  const plan = await usualNames(names, get);
  const usual = name => (plan && plan.names.get(name)) || name;
  const book = await Promise.all(names.filter(name => BOOK.includes(usual(name))).map(entryFor));
  const parts = names.filter(name => SHEET.test(usual(name)));
  const textsOf = part =>
    Promise.all(
      names.filter(name => usual(name) === part).map(async name => {
        try {
          return await get(name);
        } catch (error) {
          if (isLimit(error)) throw error;
          // damaged, and the workbook may open without it
          return Buffer.alloc(0);
        }
      })
    );
  const [rels, types] = [await textsOf(RELS), await textsOf(TYPES)];
  const main = names.find(name => usual(name) === MAIN);
  const wanted = new Set(
    readRels(rels.join('')).filter(({Type}) => OTHERS.test(Type)).map(({Target}) => keyOf(resolveTarget(withSlashes(main || MAIN), Target) || ''))
  );
  const others = names.filter(name => wanted.has(keyOf(name)) && !parts.includes(name) && !BOOK.includes(usual(name)));

  const workbook = new Workbook();
  await workbook.xlsx.load(
    zip.build([...book, ...parts.map((name, i) => sheetWith(name, i)), ...others.map(name => entryOf(name, OTHER))])
  );
  const {worksheets, warnings, _preserved: {chartsheets = []} = {}} = workbook;
  if (!worksheets.length) throw noSheets(warnings);
  const sheets = worksheets.map(sheet => ({id: sheet.id, name: sheet.name, state: sheet.state, part: parts[sheet.getCell('A1').value]}));
  return {
    sheets: inOrder(sheets, chartsheets),
    hasMacros: hasMacros(names, [...rels, ...types]),
    // The file, where the other sheets are empty. It changes `bytes`
    only(chosen) {
      const unwanted = new Set(sheets.map(({part}) => part));
      chosen.forEach(({part}) => unwanted.delete(part));
      if (!entries || !unwanted.size) return {bytes};
      if (zip.replace(bytes, unwanted, EMPTY)) return {bytes};
      // one of them has only some bytes, so it is damaged
      return {bytes: zip.build(entries.map(entry => (unwanted.has(entry.name) ? entryOf(entry.name, EMPTY) : entry)))};
    },
  };
};

// An .xlsb, as the .xlsx that the reader makes of it. Undefined for another file
const ofXlsb = async bytes => {
  const {names, get, entryFor} = await open(bytes);
  if (names.includes(MAIN) || !names.some(name => /\.bin$/i.test(name))) return undefined;
  const plan = await Xlsb.convert(names, get, []).catch(error => {
    throw error instanceof Xlsb.BadRecord ? new Damage().newError('xl/workbook.bin', 'cannot be read', error) : error;
  });
  if (!plan) return undefined;
  const {names: newNames, contents, removed} = plan;
  const entries = names
    .filter(name => !removed.has(name))
    .map(async name => {
      const newName = newNames.get(name) || name;
      const content = contents.get(newName);
      return content ? entryOf(newName, content) : {...(await entryFor(name)), name: newName};
    });
  const book = await ofXlsx(zip.build(await Promise.all(entries)));
  // the reader makes the other sheets empty
  return {...book, only: chosen => ({bytes, only: chosen.map(({name}) => name)})};
};

// Undefined for another file
const ofOds = async bytes => {
  // the first part says it, but not in the files of all programs
  if (!Ods.isOds(bytes)) {
    const {names} = await open(bytes);
    if (!names.includes('content.xml') || names.some(name => /^xl[/\\]/i.test(name))) return undefined;
  }
  const {sheets, hasMacros: has} = await Ods.sheetsOf(bytes);
  return {sheets, hasMacros: has, only: chosen => ({bytes, only: chosen.map(({name}) => name)})};
};

const ofXls = async (bytes, options) => {
  const {sheets, hasMacros: has} = await Xls.sheetsOf(bytes, options);
  // the ids of the worksheets are those that the ordinary read gives
  let id = 0;
  let last = sheets.filter(({kind}) => !kind).length;
  return {
    sheets: sheets.map(({name, state, index, kind}) => ({
      id: kind ? ++last : ++id,
      name,
      state: STATES[state] || STATES[0],
      type: XLS_TYPES[kind],
      index,
    })),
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

// The sheets of what is left of a damaged file, if the user wants that
const ofLeft = async (bytes, options) => {
  try {
    return (await ofOds(bytes)) || (await ofXlsb(bytes)) || (await ofXlsx(bytes));
  } catch (error) {
    if (options.allowIncomplete !== true || isLimit(error)) throw error;
    const {repair} = require('../xlsx/incomplete');
    const file = await repair(bytes).catch(other => {
      throw isLimit(other) ? other : error;
    });
    if (!file) throw error;
    const book = await ofXlsx(file.bytes);
    return {
      ...book,
      only(chosen) {
        const names = chosen.map(({name}) => name);
        const lost = file.warnings.filter(({worksheet}) => worksheet === undefined || names.includes(worksheet));
        return {...book.only(chosen), lost};
      },
    };
  }
};

const sheetsOf = (bytes, options = {}) => (Xls.isXls(bytes) ? ofXls(bytes, options) : ofLeft(bytes, options));

const noSheet = message => Object.assign(new Error(message), {code: 'OXCEL_NO_SHEET'});

// Of `sheets`, those with these names or places. The first place is 1
const choose = (sheets, wanted) => {
  if (!wanted) return sheets;
  const isWanted = (sheet, i, item) => (typeof item === 'number' ? item === i + 1 : item === sheet.name);
  const missing = wanted.find(item => !sheets.some((sheet, i) => isWanted(sheet, i, item)));
  if (missing !== undefined) {
    const which = typeof missing === 'number' ? `number ${missing}` : `"${missing}"`;
    throw noSheet(`The file has no sheet ${which}`);
  }
  const chosen = sheets.filter((sheet, i) => wanted.some(item => isWanted(sheet, i, item)));
  const other = chosen.find(({type}) => WORDS[type]);
  if (other) {
    throw noSheet(`The sheet "${other.name}" is ${WORDS[other.type]}, and has no rows to read. Take those of listSheets whose type is 'worksheet'`);
  }
  return chosen;
};

module.exports = {sheetsOf, noSheets, choose};
