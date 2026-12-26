// The sheets of a file and whether it has macros, without its cells
const JSZip = require('jszip');
const zip = require('../engine/zip');
const {checkInflated, checkSizes} = require('../engine/limits');
const {Refusal} = require('../engine/types');
const Xls = require('../xls');
const XLSX = require('../xlsx/xlsx');

const WORKBOOK = 'xl/workbook.xml';
const RELS = 'xl/_rels/workbook.xml.rels';
const TYPES = '[Content_Types].xml';
const STATES = ['visible', 'hidden', 'veryHidden'];
const EMPTY = Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>');

// {names, get, entries}. A zip that is unusual has no entries
const open = async bytes => {
  try {
    const entries = zip.list(bytes, true);
    const get = async name => {
      const entry = entries.find(({name: own}) => own === name);
      if (!entry) return undefined;
      checkSizes([entry.size], entry.data.length);
      return zip.unpack(entry);
    };
    return {names: entries.map(({name}) => name), get, entries};
  } catch (error) {
    if (!(error instanceof Refusal)) throw error;
  }
  const {files} = await JSZip.loadAsync(bytes);
  const get = async name => {
    const entry = files[name] || files[`/${name}`];
    if (!entry) return undefined;
    await checkInflated(entry);
    return entry.async('nodebuffer');
  };
  return {names: Object.keys(files).map(name => name.replace(/^\//, '')), get};
};

// The names that Excel looks for are in two parts. An attacker may write them in UTF-16, or with the
// numbers of the letters
const hasMacros = (names, parts) => {
  const text = parts
    .map(part => (part ? part.toString('latin1') : ''))
    .join()
    .replace(/\0/g, '')
    .replace(/&#(x?)([0-9a-f]{1,8});/gi, (all, hex, digits) => String.fromCharCode(parseInt(digits, hex ? 16 : 10)));
  return (
    names.some(name => /vbaProject[^/]*\.bin$|(^|\/)macrosheets\//i.test(name)) ||
    /ms-office\.vbaProject|relationships\/vbaProject|ms-excel\.(intl)?macrosheet|relationships\/xl(Intl)?Macrosheet/i.test(text)
  );
};

const ofXlsx = async bytes => {
  const {names, get, entries} = await open(bytes);
  const [workbook, rels, types] = [await get(WORKBOOK), await get(RELS), await get(TYPES)];
  const xlsx = new XLSX();
  const model = workbook ? await xlsx.parseWorkbook([workbook.toString()]) : {};
  const targets = new Map(((rels && (await xlsx.parseRels([rels.toString()]))) || []).map(({Id, Target}) => [Id, Target]));
  const sheets = (model.sheets || [])
    // as WorkbookXform does it: a chart sheet is no worksheet
    .map(({id, name, state = 'visible', rId}) => {
      const target = targets.get(rId);
      return {id, name, state, part: target && `xl/${target.replace(/^(\s|\/xl\/)+/, '')}`};
    })
    .filter(({part}) => /xl\/worksheets\/sheet\d+[.]xml/.test(part) && names.includes(part));
  if (!sheets.length) throw new Error('The file has no worksheet');
  return {
    sheets,
    hasMacros: hasMacros(names, [rels, types]),
    // the file, where the other sheets are empty
    only(wanted) {
      const others = new Set(sheets.filter(sheet => !wanted.includes(sheet)).map(({part}) => part));
      wanted.forEach(({part}) => others.delete(part));
      if (!entries || !others.size) return {bytes};
      const empty = {method: 0, size: EMPTY.length, data: EMPTY};
      // nobody looks at the crc
      const list = entries.map(entry => ({crc: 0, ...entry, ...(others.has(entry.name) ? empty : {})}));
      return {bytes: zip.build(list.map(entry => ({...entry, data: [entry.data]})))};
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

module.exports = {sheetsOf, choose};
