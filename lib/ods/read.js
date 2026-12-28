// Fills a workbook with what an .ods has
const {parse, childrenOf, childOf, find, textOf} = require('./xml');
const {Styles} = require('./styles');
const {Rules} = require('./rules');
const {Body} = require('./body');
const {setPage, setViews} = require('./page');
const {toExcel, areaOf, excelSheet, excelWord, UnknownFormula} = require('./formulas');
const {isTrue} = require('./units');
const {isLimit} = require('../engine/limits');
const {Warnings} = require('../xlsx/keep/warnings');
const {moveFormula, isRelative} = require('../utils/move-formula');
const colCache = require('../utils/col-cache');
const {LETTER, LETTER_OR_DIGIT} = require('../utils/letters');

const CONTENT = 'content.xml';
const SPREADSHEET = ['office:document-content', 'office:body', 'office:spreadsheet'];
const MAX_NAME = 31;
const GOOD_NAME = new RegExp(`^[${LETTER}_\\\\][${LETTER_OR_DIGIT}_.\\\\?]*$`, 'u');

// The names of the sheets in the file and the ones here. Excel takes fewer characters
const namesOf = list => {
  const taken = new Set();
  const names = new Map();
  // those that are good first, so no other one takes their name
  const isGood = name =>
    !!name && name.length <= MAX_NAME && !/[*?:/\\[\]]|^'|'$/.test(name) && name !== 'History';
  [...list.filter(isGood), ...list.filter(name => !isGood(name))].forEach(name => {
    if (names.has(name)) return;
    const base = (name.replace(/[*?:/\\[\]]/g, '_').replace(/^'+|'+$/g, '') || 'Sheet').replace(
      /^History$/,
      'History_'
    );
    let own = base.slice(0, MAX_NAME);
    for (let i = 2; taken.has(own.toLowerCase()); i++)
      own = `${base.slice(0, MAX_NAME - 3 - `${i}`.length)} (${i})`;
    taken.add(own.toLowerCase());
    names.set(name, own);
  });
  return names;
};

// The sheets, without a look at their rows: [{name, style}]
// Those with the cells of another file, that LibreOffice keeps for its formulas, are not there
const isKept = name => /^'.*'#/.test(name);
const listOf = content => {
  const list = [];
  const styles = new Map();
  const path = [];
  let depth = 0;
  let style;
  parse(content, {
    open(name, attributes) {
      if (name === 'table:table' && !depth && path[path.length - 1] === SPREADSHEET[2]) {
        list.push({name: attributes['table:name'] || '', style: attributes['table:style-name']});
      }
      if (depth || name === 'table:table') {
        depth++;
        return;
      }
      path.push(name);
      if (name === 'style:style')
        style = attributes['style:family'] === 'table' ? attributes['style:name'] : undefined;
      else if (name === 'style:table-properties' && style !== undefined)
        styles.set(style, attributes);
    },
    close() {
      if (depth) depth--;
      else path.pop();
    },
    text() {},
  });
  return list
    .filter(({name}) => !isKept(name))
    .map(({name, style: own}) => ({
      name,
      isHidden: (styles.get(own) || {})['table:display'] === 'false',
    }));
};

const sheetsOf = content => {
  const list = listOf(content);
  const names = namesOf(list.map(({name}) => name));
  return list.map(({name, isHidden}, i) => ({
    id: i + 1,
    name: names.get(name),
    state: isHidden ? 'hidden' : 'visible',
  }));
};

// ---------------------------------------------------------------------------------------------

const dateOf = text => {
  // without a zone it is a time of the place, and nobody knows which one
  const date = new Date(/^\d{4}-\d\d-\d\dT[\d:.]+$/.test(text) ? `${text}Z` : text);
  return Number.isNaN(date.getTime()) ? undefined : date;
};

const setMeta = (workbook, meta) => {
  const all = find(meta, 'office:document-meta', 'office:meta');
  if (!all) return;
  const get = name => {
    const item = childOf(all, name);
    return (item && textOf(item)) || undefined;
  };
  const dated = (key, name) => {
    const date = get(name) && dateOf(get(name));
    if (date) workbook[key] = date;
  };
  workbook.creator = get('meta:initial-creator') || get('dc:creator') || workbook.creator;
  workbook.lastModifiedBy = get('dc:creator') || workbook.lastModifiedBy;
  dated('created', 'meta:creation-date');
  dated('modified', 'dc:date');
  dated('lastPrinted', 'meta:print-date');
  workbook.title = get('dc:title');
  workbook.subject = get('dc:subject');
  workbook.description = get('dc:description');
  workbook.language = get('dc:language');
  const words = childrenOf(all, 'meta:keyword').map(textOf).filter(Boolean);
  if (words.length) workbook.keywords = words.join(', ');
  childrenOf(all, 'meta:user-defined').forEach(item => {
    const key = {Company: 'company', Manager: 'manager', Category: 'category'}[
      item.attributes['meta:name']
    ];
    if (key) workbook[key] = textOf(item);
  });
};

// Reads the names of the workbook, and of the sheets that have some of their own
const setNames = (workbook, root, body, warn) => {
  const {rename} = body;
  const model = [];
  const taken = new Set();
  const add = (item, localSheetId) => {
    const {attributes} = item;
    const name = attributes['table:name'];
    const key = `${localSheetId} ${(name || '').toLowerCase()}`;
    // these are in the sheets already
    if (!name || /^_xlnm\./i.test(name) || taken.has(key)) return;
    if (!GOOD_NAME.test(name)) {
      warn('names');
      return;
    }
    const entry = {name: excelWord(name), ranges: []};
    if (localSheetId !== undefined) entry.localSheetId = localSheetId;
    try {
      const range =
        attributes['table:cell-range-address'] || attributes['table:target-range-address'];
      let formula =
        range === undefined
          ? toExcel(attributes['table:expression'] || '', rename)
          : toExcel(`of:=[${range}]`, rename);
      if (
        range !== undefined &&
        !/^(?:.*!)?\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?$/.test(formula) &&
        !formula
      )
        return;
      // Excel starts at A1
      const base = attributes['table:base-cell-address'];
      if (item.name === 'table:database-range') formula = absolute(range, rename);
      else if (base && isRelative(formula)) {
        const {top, left} = areaOf(base, rename);
        formula = moveFormula(formula, 1 - top, 1 - left);
      }
      if (/^(?:'(?:[^']|'')+'|[^'!,()"]+)!\$[A-Z]+\$\d+(?::\$[A-Z]+\$\d+)?$/.test(formula))
        entry.ranges.push(formula);
      else entry.formula = formula;
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      warn('names');
      return;
    }
    if (!entry.ranges.length && !entry.formula) return;
    taken.add(key);
    model.push(entry);
  };
  const addAll = (list, index) =>
    ((list && list.children) || []).forEach(item => item.attributes && add(item, index));
  addAll(childOf(root, 'table:named-expressions'));
  (body.localNames || []).forEach(({names, index}) => addAll(names, index));
  childrenOf(childOf(root, 'table:database-ranges'), 'table:database-range').forEach(item => {
    if (!/^__/.test(item.attributes['table:name'] || '__')) add(item);
  });
  if (model.length) workbook.definedNames.setModel(model, workbook.worksheets, true);
};

const absolute = (range, rename) => {
  const {sheet, top, left, bottom, right} = areaOf(range, rename);
  return `${sheet === undefined ? '' : `${excelSheet(sheet)}!`}$${colCache.n2l(
    left
  )}$${top}:$${colCache.n2l(right)}$${bottom}`;
};

const setFilters = (workbook, root, {rename}, warn) => {
  const isOwn = ({attributes}) => /^__/.test(attributes['table:name'] || '__');
  const list = childrenOf(childOf(root, 'table:database-ranges'), 'table:database-range');
  // that of a sheet comes before those of ranges with a name
  [...list.filter(isOwn), ...list.filter(item => !isOwn(item))].forEach(item => {
    const {attributes} = item;
    if (!isTrue(attributes['table:display-filter-buttons'])) return;
    let area;
    try {
      area = areaOf(attributes['table:target-range-address'] || '', rename);
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      return;
    }
    const sheet = workbook.getWorksheet(area.sheet);
    if (!sheet) return;
    const n2l = col => colCache.n2l(col);
    if (!sheet.autoFilter)
      sheet.autoFilter = `${n2l(area.left)}${area.top}:${n2l(area.right)}${area.bottom}`;
    if (childOf(item, 'table:filter')) warn('filters', sheet);
  });
};

// ---------------------------------------------------------------------------------------------

const fill = async (workbook, {file, parts, options, counterOf}) => {
  const {styles: stylesTree, settings, meta} = parts;
  setMeta(workbook, meta);
  const warnings = new Warnings(workbook.warnings);
  const pictures = new Map();
  // the workbook has them at once, and their bytes after the sheets
  const picture = (name, extension) => {
    if (!pictures.has(name)) {
      const isThere = file.names.includes(name);
      const number = isThere
        ? workbook.addImage({extension, name: `image${workbook.media.length + 1}`})
        : undefined;
      pictures.set(name, isThere && {number});
    }
    return pictures.get(name);
  };
  const content = await file.get(CONTENT);
  const names = namesOf(listOf(content).map(({name}) => name));
  let body;
  let styles;
  const warn = (kind, sheet = body && body.sheet) => {
    // the sheets that nobody wants are not here
    warnings.add(`${kind}.ods`, sheet ? sheet.name : undefined);
  };
  const {only} = options.filled || {};
  body = new Body(workbook, {
    names,
    only,
    newCounter: () => counterOf(options),
    warn,
    picture,
  });
  const pages = [];
  const start = body._start.bind(body);
  body._start = attributes => {
    const isWanted = start(attributes);
    const own = styles.find('table', attributes['table:style-name']);
    if (isWanted)
      pages.push([body.sheet, (own && own.attributes['style:master-page-name']) || 'Default']);
    return isWanted;
  };
  body.read(content, {
    onStart(root) {
      styles = new Styles({content: root, styles: stylesTree});
      const book = find(root, ...SPREADSHEET);
      const calculation = childOf(book, 'table:calculation-settings');
      const date = childOf(calculation, 'table:null-date');
      const date1904 =
        !!date &&
        /^1904-01-01/.test(
          date.attributes['table:date-value'] || date.attributes['table:date-value-type'] || ''
        );
      if (date1904) workbook.properties.date1904 = true;
      const rules = new Rules({styles, rename: body.rename, date1904, warn});
      rules.setValidations(
        childrenOf(childOf(book, 'table:content-validations'), 'table:content-validation')
      );
      Object.assign(body, {styles, rules, date1904});
      workbook.defaultFont = {...styles.completeFont(styles.baseFont)};
    },
    onEnd(root) {
      body.sheet = undefined;
      const book = find(root, ...SPREADSHEET);
      if (!book) throw new Error('it has no sheets');
      setNames(workbook, book, body, warn);
      setFilters(workbook, book, body, warn);
      if (childOf(book, 'table:data-pilot-tables')) warn('pivotTables');
      if (childOf(book, 'table:tracked-changes')) warn('sharedWorkbook');
      if (childOf(book, 'table:dde-links')) warn('externalLinks');
      if (isTrue(book.attributes['table:structure-protected'])) warn('workbookProtection');
    },
  });
  pages.forEach(([sheet, name]) => setPage(sheet, name, styles));
  setViews(workbook, settings, body.sheets);
  if (
    file.names.some(name =>
      /^(?:Basic|Scripts)\/.*\.(?!xml$)|^Basic\/.*\/(?!script-l[bc]\.xml$)/.test(name)
    )
  )
    warn('macros', undefined);
  for (const [name, own] of pictures) {
    // eslint-disable-next-line no-await-in-loop
    if (own) workbook.media[own.number].buffer = await file.get(name);
  }
};

const read = async (workbook, source) => {
  // a file that cannot be read changes nothing
  const before = {...workbook};
  const {_definedNames: names} = workbook;
  const {_all, _ofFile} = names;
  const {constructor: Workbook} = Object.getPrototypeOf(workbook);
  workbook.model = new Workbook().model;
  try {
    await fill(workbook, source);
  } catch (error) {
    Object.keys(workbook).forEach(key => {
      if (!(key in before)) delete workbook[key];
    });
    Object.assign(workbook, before);
    Object.assign(names, {_all, _ofFile});
    if (isLimit(error) || error.part || error.code) throw error;
    throw source.damaged(CONTENT, error);
  }
  return workbook;
};

module.exports = {read, sheetsOf};
