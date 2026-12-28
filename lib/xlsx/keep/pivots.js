// Pivot tables of a file, their data (a cache), and the slicers and timelines that filter them or a table.
// oxcel does not calculate them. It tells Excel to do so if their source has changed.
const lazy = require('../../utils/lazy')({
  utils: () => require('../../utils/utils'),
  colCache: () => require('../../utils/col-cache'),
  RelType: () => require('../rel-type'),
  Xml: () => require('./xml'),
  Hash: () => require('./hash'),
  Moves: () => require('./moves'),
  Values: () => require('./values'),
  Follow: () => require('./follow'),
  References: () => require('../../utils/references'),
});

const toText = data => (Buffer.isBuffer(data) ? data : Buffer.from(data.data || data)).toString();

// a tag with some attributes: for these there is no need to look at all the elements of a big part
const SOURCE = /<(?:[\w-]+:)?worksheetSource\b[^<>]*>/;
const RANGE_SETS = /<(?:[\w-]+:)?rangeSet\b[^<>]*>/g;

const attributesOf = tag => lazy.Xml.rootOf(tag.endsWith('/>') ? tag : `${tag.slice(0, -1)}/>`).attributes;
const withAttributes = (tag, values) => {
  let result = tag;
  Object.keys(values).forEach(name => {
    const own = new RegExp(`(\\s${name}\\s*=\\s*)(?:"[^"]*"|'[^']*')`);
    if (own.test(result)) result = result.replace(own, (_all, start) => `${start}"${values[name]}"`);
    else
      result = `${result.slice(0, result.endsWith('/>') ? -2 : -1)} ${name}="${values[name]}"${
        result.endsWith('/>') ? '/>' : '>'
      }`;
  });
  return result;
};

// The cells that a cache is made of: {sheet, ref, name}, or undefined if they are not in a workbook
const sourceOf = text => {
  const [tag] = SOURCE.exec(text) || [];
  if (!tag) return undefined;
  const attributes = attributesOf(tag);
  // in another file
  if ([...attributes.keys()].some(name => /:id$/.test(name))) return undefined;
  const get = name => (attributes.has(name) ? lazy.utils.xmlDecode(attributes.get(name)) : undefined);
  return {tag, sheet: get('sheet'), ref: get('ref'), name: get('name')};
};

// the row, without a place for it in the memory of the sheet
const rowAt = (worksheet, number) => {
  const made = worksheet._madeRows[number - 1];
  if (made || !worksheet._lazy || !worksheet._lazy.has(number)) return made;
  return worksheet._lazy.makeRow(worksheet, number);
};

const printOf = (worksheet, ref) => {
  const {top, left, bottom, right} = lazy.colCache.decode(ref);
  if (!(top > 0 && left > 0)) return undefined;
  const last = Math.min(bottom || top, worksheet._madeRows.length);
  let print = `${(right || left) - left}`;
  let lines = [];
  const finish = () => {
    print = String(lazy.Hash.hash(lines.join('\n') + print));
    lines = [];
  };
  for (let r = top; r <= last; r++) {
    const row = rowAt(worksheet, r);
    const texts = [];
    if (row) {
      const end = Math.min(right || left, row.cellCount);
      for (let c = left; c <= end; c++) {
        const cell = row.findCell(c);
        texts.push(cell ? lazy.Values.valueText(cell.value) : '');
      }
    }
    lines.push(texts.join('\t').trimEnd());
    if (lines.length === 1000) finish();
  }
  finish();
  return print;
};

// where a table or a name of the workbook is: {worksheet, ref}
const findName = (workbook, name) => {
  const key = name.toLowerCase();
  for (const worksheet of workbook.worksheets) {
    for (const {table} of Object.values(worksheet.tables)) {
      const names = [table.displayName, table.name, table.preserved && table.preserved.name];
      if (names.some(own => own && String(own).toLowerCase() === key) && table.tableRef)
        return {worksheet, ref: table.tableRef, table};
    }
  }
  const {ranges = []} = workbook.definedNames.getRanges(name) || {};
  if (ranges.length !== 1) return undefined;
  const {sheetName, dimensions, address} = lazy.colCache.decodeEx(ranges[0]);
  // a name may have cells of no sheet
  const worksheet = sheetName && workbook._sheetOfName(sheetName);
  return worksheet && {worksheet, ref: dimensions || address};
};

// true if a table or a name was there when the file was read and is not now, or if its cells are gone
const isNameLost = (workbook, name, print) => {
  const key = name.toLowerCase();
  const entries = workbook.definedNames.model.filter(entry => entry.name.toLowerCase() === key);
  if (!entries.length) return print !== undefined;
  const {_sheetNames: names} = workbook;
  return entries.every(entry => {
    const {ranges, formula} = names ? names.definedName(entry) : entry;
    return (formula || ranges.join(',')).includes(lazy.References.LOST);
  });
};

// `find(name)` gives {worksheet, moves} for a sheet of the file
const sourceNow = (workbook, {sheet, ref, name}, find) => {
  if (name) return findName(workbook, name);
  const found = sheet && ref && find(sheet);
  const range = found && lazy.Moves.moveReference(ref.replace(/\$/g, ''), found.moves);
  // whole columns
  if (!range || !/\d/.test(range)) return undefined;
  return {worksheet: found.worksheet, ref: range};
};

const printNow = (workbook, source, find) => {
  try {
    const {worksheet, ref} = sourceNow(workbook, source, find) || {};
    return worksheet && printOf(worksheet, ref);
  } catch (error) {
    // a value that cannot be a text. The data is calculated again
    return undefined;
  }
};

// Remembers the source of each pivot table of a file that was read now
const fingerprint = workbook => {
  const {pivotCaches = []} = workbook._preserved || {};
  pivotCaches.forEach(cache => {
    const source = sourceOf(toText(cache.part.data));
    if (!source) return;
    const print = printNow(workbook, source, name => ({worksheet: workbook.getWorksheet(name), moves: []}));
    if (print) cache.print = print;
  });
};

// A cache where the sheets have their names of now, and that Excel calculates again if it must
const followCache = (part, print, {workbook, references}) => {
  const text = toText(part.data);
  const source = sourceOf(text);
  let result = text;
  // true if a refresh would read other cells than those of the file
  let isLost = false;
  if (source) {
    const find = name => {
      const sheet = references.find(name);
      return sheet && {worksheet: workbook.getWorksheet(sheet.id), moves: sheet.moves};
    };
    const now = printNow(workbook, source, find);
    const values = {};
    const sheet = source.sheet && references.find(source.sheet);
    const ref = sheet && source.ref && lazy.Moves.moveReference(source.ref, sheet.moves);
    const isGone = !!sheet && !!source.ref && !ref;
    if (sheet && !references.isSame) {
      values.sheet = lazy.utils.xmlEncode(sheet.name);
      if (ref) values.ref = ref;
    }
    const named = source.name && findName(workbook, source.name);
    if (named && named.table) {
      const {displayName, name, preserved} = named.table;
      if (preserved && preserved.name === source.name) values.name = lazy.utils.xmlEncode(displayName || name);
    }
    result = result.replace(source.tag, () => withAttributes(source.tag, values));
    // without its sheet Excel could only fail, and without its cells it would read those that came there
    const isThere = source.name ? named || !isNameLost(workbook, source.name, print) : sheet && !isGone;
    isLost = !isThere;
    if (isThere && (now === undefined || now !== print)) {
      const at = result.search(/<(?:[\w-]+:)?pivotCacheDefinition\b/);
      const end = result.indexOf('>', at);
      if (at >= 0)
        result =
          result.slice(0, at) + withAttributes(result.slice(at, end + 1), {refreshOnLoad: '1'}) + result.slice(end + 1);
    }
  }
  if (!references.isSame) {
    result = result.replace(RANGE_SETS, tag => {
      const attributes = attributesOf(tag);
      const isOther = [...attributes.keys()].some(name => /:id$/.test(name));
      if (isOther || !attributes.has('sheet')) return tag;
      const sheet = references.find(lazy.utils.xmlDecode(attributes.get('sheet')));
      if (!sheet) {
        isLost = true;
        return tag;
      }
      const values = {sheet: lazy.utils.xmlEncode(sheet.name)};
      const ref = attributes.has('ref') && lazy.Moves.moveReference(attributes.get('ref'), sheet.moves);
      if (ref) values.ref = ref;
      if (ref === undefined) isLost = true;
      return withAttributes(tag, values);
    });
  }
  if (isLost) {
    result = result.replace(DEFINITION, tag => tag.replace(/\srefreshOnLoad\s*=\s*(?:"[^"]*"|'[^']*')/, ''));
  }
  return result === text ? part.data : Buffer.from(result);
};

const DEFINITION = /<(?:[\w-]+:)?pivotCacheDefinition\b[^>]*>/;

const nameOfPivot = data => {
  const text = toText(data);
  const at = text.search(/<(?:[\w-]+:)?pivotTableDefinition\b/);
  const end = text.indexOf('>', at);
  return at < 0 || end < 0 ? undefined : attributesOf(text.slice(at, end + 1)).get('name');
};

// a pivot table with the number that its cache has now, and in its place
const followPivot = (data, cacheId, moves) => {
  const text = toText(data);
  const at = text.search(/<(?:[\w-]+:)?pivotTableDefinition\b/);
  const end = text.indexOf('>', at);
  if (at < 0 || end < 0) return data;
  let result =
    text.slice(0, at) +
    withAttributes(text.slice(at, end + 1), cacheId === undefined ? {} : {cacheId}) +
    text.slice(end + 1);
  if (moves.length) {
    result = result.replace(/<(?:[\w-]+:)?location\b[^<>]*>/, tag => {
      const ref = attributesOf(tag).get('ref');
      const now = ref && lazy.Moves.moveReference(ref, moves);
      return now ? withAttributes(tag, {ref: now}) : tag;
    });
  }
  return result === text ? data : Buffer.from(result);
};

// the elements of a pivot table and of its data that have a number format
const FORMATTED = /<(?:[\w-]+:)?(?:cacheField|pivotField|dataField)\s(?:[^<>"']|"[^"]*"|'[^']*')*>/g;
const FORMAT_ID = /(\snumFmtId\s*=\s*["'])(\d+)/;

// The number formats that a part uses, as {id: code}, or undefined. `codeOf(id)` gives one of the file, and
// nothing for one that every file has
const formatsOf = (data, codeOf) => {
  const formats = {};
  (toText(data).match(FORMATTED) || []).forEach(tag => {
    const [, , id] = FORMAT_ID.exec(tag) || [];
    const code = id && codeOf(id);
    if (code) formats[id] = code;
  });
  return Object.keys(formats).length ? formats : undefined;
};

// The numbers of the formats are others in the file that is written. `idOf(code)` gives them
const withFormats = (data, formats, idOf) =>
  Buffer.from(toText(data).replace(FORMATTED, tag =>
    tag.replace(FORMAT_ID, (all, start, id) => (formats[id] ? start + idOf(formats[id]) : all))
  ));

const PIVOT_ITEMS = /<((?:[\w-]+:)?pivotTable)\s[^<>]*>(?:<\/\1\s*>)?/g;

// The cache of a slicer or a timeline: {name, data}, or {name} if what it filters is gone. `hasPivot(id,
// name)` gives the sheet that has a pivot table now, and `hasTable(id, column)` is true for a table
const followSlicerCache = (data, {findPivot, hasTable}) => {
  const text = toText(data);
  const root = lazy.Xml.rootOf(text);
  if (!root) return {};
  const name = root.attributes.get('name');
  let had = 0;
  let has = 0;
  let result = text.replace(PIVOT_ITEMS, tag => {
    const attributes = attributesOf(/^<[^<>]*>/.exec(tag)[0]);
    if (!attributes.has('tabId')) return tag;
    had++;
    const sheet = findPivot(+attributes.get('tabId'), attributes.get('name'));
    if (!sheet) return '';
    has++;
    return `${sheet.id}` === attributes.get('tabId')
      ? tag
      : tag.replace(/(tabId\s*=\s*)(?:"[^"]*"|'[^']*')/, (_all, start) => `${start}"${sheet.id}"`);
  });
  if (had && !has) return {name};
  const [table] = /<(?:[\w-]+:)?tableSlicerCache\b[^<>]*>/.exec(text) || [];
  if (table) {
    const attributes = attributesOf(table);
    if (!hasTable(+attributes.get('tableId'), +attributes.get('column'))) return {name};
  }
  if (had !== has) result = lazy.Follow.change(result.slice(result.indexOf(`<${root.name}`)), () => undefined);
  return {name, data: result === text ? data : Buffer.from(result)};
};

// The slicers of a sheet: {data, lost: [name]}. `data` is undefined if none of them is left
const followSlicers = (data, hasCache) => {
  const text = toText(data);
  const root = lazy.Xml.rootOf(text);
  if (!root) return {lost: []};
  const all = lazy.Xml.innerOf(text, root);
  const lost = all.filter(({attributes}) => !hasCache(attributes.get('cache')));
  const names = lost.map(({attributes}) => attributes.get('name'));
  if (!lost.length) return {data, lost: names};
  if (lost.length === all.length) return {lost: names};
  const own = lazy.Follow.change(text.slice(root.start, root.end), ({local}, attributes) =>
    (local === 'slicer' || local === 'timeline') && attributes.has('cache') && !hasCache(attributes.get('cache'))
      ? lazy.Follow.DROP
      : undefined
  );
  return {data: Buffer.from(text.slice(0, root.start) + own), lost: names};
};

// One regular expression for the element would take minutes with a file made for that
const withoutPivotSource = text => {
  const open = /<((?:[\w-]+:)?)pivotSource\b/.exec(text);
  const close = open ? text.indexOf(`</${open[1]}pivotSource`, open.index) : -1;
  const end = close < 0 ? -1 : text.indexOf('>', close);
  return end < 0 ? text : text.slice(0, open.index) + text.slice(end + 1);
};

// A chart of a pivot table: <c:name>[Book.xlsx]Sheet!Pivot</c:name>. `find(sheet, pivot)` gives the
// sheet that has it now. Without its pivot table it is a normal chart of the same cells
const followPivotChart = (text, find) => {
  const at = text.search(/<(?:[\w-]+:)?pivotSource\b/);
  if (at < 0) return text;
  const [all, start, name] = /^([^>]*>\s*<(?:[\w-]+:)?name\s*>)([^<]*)/.exec(text.slice(at, at + 2000)) || [];
  const [, quote, book, sheetName, pivot] =
    /^('?)(\[[^\]]*\])?(.*?)'?!([^!]*)$/.exec(lazy.utils.xmlDecode(name || '')) || [];
  const sheet = pivot && find(quote ? sheetName.replace(/''/g, '\'') : sheetName, pivot);
  if (!sheet) return withoutPivotSource(text);
  const now = quote
    ? `'${book || ''}${sheet.name.replace(/'/g, '\'\'')}'!${pivot}`
    : `${book || ''}${sheet.name}!${pivot}`;
  return text.slice(0, at) + start + lazy.utils.xmlEncode(now) + text.slice(at + all.length);
};

const isPivotRel = ({Type, part}) => Type === lazy.RelType.PivotTable && !!part;

module.exports = {
  toText,
  sourceOf,
  fingerprint,
  formatsOf,
  withFormats,
  followCache,
  nameOfPivot,
  followPivot,
  followSlicerCache,
  followSlicers,
  followPivotChart,
  isPivotRel,
};
