// The ranges and names that a pivot table or a consolidated sheet of an .xls takes its data from. The
// engine gives them as native/src/xls_pivots.rs says: ["ref",[top,bottom,left,right],"file"] or
// ["name","name","file"]
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const {element} = require('./xml');
const {rangeOf: placeOf, isKnown} = require('./links');

const OWN_FILE = '\u0002';
// the last row of a whole column. That of Excel 5.0 is also in some records of Excel 97 and later
const LAST = 65535;
const OLD_LAST = 16383;

// MS-XLS 2.4.82
const FUNCTIONS = ['average', 'countNums', 'count', 'max', 'min', 'product', 'stdDev', 'stdDevp', 'sum', 'var', 'varp'];

const text = value => utils.escapeCodes(value || '') || undefined;

const rangeOf = (top, left, bottom, right, lasts = [LAST]) => {
  const [from, to] = [left, right].map(col => colCache.n2l(col + 1));
  if (!top && lasts.includes(bottom)) return `${from}:${to}`;
  const first = `${from}${top + 1}`;
  return top === bottom && left === right ? first : `${first}:${to}${bottom + 1}`;
};

// The attributes of one of them, or undefined if it is not known. `own` is what
// `placesOf` gives, `idOf` keeps where another workbook is and gives its id, and `lasts` are the rows that are the last one
const sourceOf = ([how, what, file], own, idOf, lasts) => {
  const isRange = how === 'ref';
  const isOwn = !file || file.startsWith(OWN_FILE);
  const nameNow = () => (isOwn && own.names.get(what.toLowerCase())) || what;
  const attributes = isRange ? {ref: rangeOf(what[0], what[2], what[1], what[3], lasts)} : {name: text(nameNow())};
  if (!file) return isRange ? undefined : attributes;
  if (isOwn) {
    const sheet = own.sheets.get(file.slice(1).toLowerCase());
    return sheet !== undefined ? {...attributes, sheet: text(sheet)} : undefined;
  }
  const {sheet, target} = placeOf(file);
  if (isRange && !sheet) return undefined;
  return {...attributes, sheet: text(sheet), 'r:id': idOf({...target, TargetMode: 'External'}, isKnown(target))};
};

// The sheets of this workbook and its names, by what the file calls them. Some have another name now: `was` is
// the old one of a sheet, and `renamed` are the names, as [old, new]
const placesOf = (sheets, renamed) => {
  const byName = new Map();
  sheets.forEach(({name, was}) => was !== undefined && byName.set(was.toLowerCase(), name));
  sheets.forEach(({name}) => byName.set(name.toLowerCase(), name));
  return {sheets: byName, names: new Map(renamed)};
};

// What a sheet consolidates, as {xml, rels, lost, places}. `places` are the workbooks that are nowhere
const consolidationOf = ([kind, left, top, isLinked], sources, own, isOld) => {
  const rels = [];
  let places = 0;
  const idOf = (rel, isFound) => {
    if (!isFound) places++;
    const Id = `rIdSource${rels.length + 1}`;
    rels.push({Id, ...rel});
    return Id;
  };
  const all = sources.map(source => sourceOf(source, own, idOf, [isOld ? OLD_LAST : LAST]));
  const known = all.filter(Boolean);
  const name = FUNCTIONS[kind];
  const attributes = {
    'xmlns:r': rels.length ? 'http://schemas.openxmlformats.org/officeDocument/2006/relationships' : undefined,
    function: name === 'sum' ? undefined : name,
    leftLabels: left ? 1 : undefined,
    topLabels: top ? 1 : undefined,
    link: isLinked ? 1 : undefined,
  };
  const xml = element(
    'dataConsolidate',
    attributes,
    known.length > 0 && element('dataRefs', {count: known.length}, known.map(one => element('dataRef', one)))
  );
  return {xml, rels, places, lost: all.length - known.length + (name && isLinked !== undefined ? 0 : 1)};
};

module.exports = {LASTS: [OLD_LAST, LAST], placesOf, rangeOf, sourceOf, consolidationOf};
