// What an .xls has and ExcelJS does not model, as the elements of an .xlsx. A sheet and the workbook
// keep them in `preserved.elements`. See ../xlsx/preserve-read.js
/* eslint-disable no-bitwise */
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const {element} = require('./xml');
const {ICONS} = require('./rules');
const {securityOf} = require('./security');

// first row, last row, first column, last column
const rangeOf = ([top, bottom, left, right]) => {
  const last = [Math.max(top, bottom), Math.max(left, right)];
  const [from, to] = [[top, left], last].map(([row, col]) =>
    colCache.encodeAddress(Math.min(row, 65535) + 1, Math.min(col, 255) + 1)
  );
  return from === to ? from : `${from}:${to}`;
};

const COMPARISONS = [undefined, 'lessThan', undefined, 'lessThanOrEqual', 'greaterThan', 'notEqual', 'greaterThanOrEqual'];
const BLANK = 12;
const NOT_BLANK = 14;

// An element that can still change, as in ../xlsx/xform/table/node-xform.js
const node = (tag, attributes, children = []) => {
  const known = Object.keys(attributes).filter(name => attributes[name] !== undefined);
  return {
    tag,
    attributes: Object.fromEntries(known.map(name => [name, String(attributes[name])])),
    children: children.filter(Boolean),
  };
};
const xmlOf = ({tag, attributes, children}) => element(tag, attributes, children.map(xmlOf));

const customOf = value => {
  const [operator, operand] = value;
  if (operator === NOT_BLANK) return node('customFilter', {operator: 'notEqual', val: ' '});
  if (operator === BLANK) return node('customFilter', {val: ''});
  return node('customFilter', {operator: COMPARISONS[operator], val: operand});
};

// The values of a column that a filter shows, or undefined if there is nothing to say
const criteriaOf = ([, flags, ...values]) => {
  const [one, two] = values;
  if (flags & 16) {
    // it also has the value that this comes to
    return node('top10', {top: flags & 32 ? undefined : 0, percent: flags & 64 ? 1 : undefined, val: flags >> 7, filterVal: one ? one[1] : undefined});
  }
  if (!one && !two) return undefined;
  const isOr = (flags & 3) === 1;
  const list = values.filter(Boolean);
  // what the user picks from the list
  if ((list.length === 1 || isOr) && list.every(([operator]) => operator === 2 || operator === BLANK)) {
    const texts = list.filter(([operator]) => operator !== BLANK);
    const isBlank = texts.length < list.length;
    if (!texts.some(([, text]) => /[*?]/.test(text))) {
      return node('filters', {blank: isBlank ? 1 : undefined}, texts.map(([, val]) => node('filter', {val})));
    }
  }
  return node('customFilters', {and: list.length > 1 && !isOr ? 1 : undefined}, list.map(customOf));
};

const UNITS = ['year', 'month', 'day', 'hour', 'minute', 'second'];
const MOMENTS = {
  1: 'aboveAverage',
  2: 'belowAverage',
  8: 'tomorrow',
  9: 'today',
  10: 'yesterday',
  11: 'nextWeek',
  12: 'thisWeek',
  13: 'lastWeek',
  14: 'nextMonth',
  15: 'thisMonth',
  16: 'lastMonth',
  17: 'nextQuarter',
  18: 'thisQuarter',
  19: 'lastQuarter',
  20: 'nextYear',
  21: 'thisYear',
  22: 'lastYear',
  23: 'yearToDate',
};
// the quarters, and the months
for (let i = 0; i < 16; i++) MOMENTS[24 + i] = i < 4 ? `Q${i + 1}` : `M${i - 3}`;

// a filter of Excel 2007
const newCriteriaOf = ([, , , kind, moment, iconSet, iconId, look, ...values], dxfOf) => {
  if (kind === 3) return iconSet < 0 ? node('iconFilter', {iconSet: ICONS[0]}) : ICONS[iconSet] && node('iconFilter', {iconSet: ICONS[iconSet], iconId});
  // the color of cells or of fonts
  if (kind) return look ? node('colorFilter', {dxfId: dxfOf(look), cellColor: kind === 2 ? 0 : undefined}) : undefined;
  if (moment) return MOMENTS[moment] && node('dynamicFilter', {type: MOMENTS[moment]});
  if (!values.length || values.includes(null)) return undefined;
  const isBlank = values.some(([operator]) => operator === BLANK);
  const children = values.map(value => {
    const [unit, ...date] = value;
    if (value.length === 2) return unit === BLANK ? undefined : node('filter', {val: value[1]});
    const attributes = {};
    UNITS.slice(0, unit + 1).forEach((name, i) => (attributes[name] = date[i]));
    return node('dateGroupItem', {...attributes, dateTimeGrouping: UNITS[Math.min(unit, 5)]});
  });
  return node('filters', {blank: isBlank ? 1 : undefined}, children);
};

// it only says that a column has no arrow
const isEmpty = ([, , , kind, moment, , , , ...values]) => !kind && !moment && !values.length;

// what a sort is a part of
const IN_SHEET = 0;
const IN_TABLE = 1;
const IN_FILTER = 2;
const IN_QUERY = 3;
const placeOf = flags => (flags >> 3) & 7;

// the first row of a filter and of a table is not one that moves
const hasHeader = ([flags, , [top, bottom]]) => [IN_TABLE, IN_FILTER].includes(placeOf(flags)) && top < bottom;

// How a range is sorted, or undefined if a part of it is not there. `lookOf` keeps a look with a
// color and gives its number
const sortOf = (sort, lookOf, isAfterHeader = hasHeader(sort)) => {
  const [flags, , range, ...conditions] = sort;
  if (!conditions.length || conditions.includes(null)) return undefined;
  const list = conditions.map(([options, ref, iconSet, iconId, customList]) => {
    const by = (options >> 1) & 15;
    const isColor = by === 1 || by === 2;
    const dxfId = isColor ? lookOf(iconSet, by === 1 ? 'fill' : 'font') : undefined;
    if (isColor && dxfId === undefined) return undefined;
    return element('sortCondition', {
      descending: options & 1 ? 1 : undefined,
      sortBy: [undefined, 'cellColor', 'fontColor', 'icon'][by],
      dxfId,
      ref: rangeOf(ref),
      customList: customList || undefined,
      iconSet: by === 3 ? ICONS[iconSet] : undefined,
      iconId: by === 3 && iconId < 5 ? iconId : undefined,
    });
  });
  if (list.includes(undefined)) return undefined;
  const [top, bottom, ...columns] = range;
  return element(
    'sortState',
    {
      columnSort: flags & 1 ? 1 : undefined,
      caseSensitive: flags & 2 ? 1 : undefined,
      ref: rangeOf([isAfterHeader ? top + 1 : top, bottom, ...columns]),
    },
    list
  );
};

// the table of a filter that is in no table
const NO_TABLE = 0xffffffff;

// {xml, lost}
const filterOf = (ref, filters, newFilters, sort, dxfOf) => {
  const columns = new Map();
  let lost = 0;
  const add = (colId, criteria, hiddenButton) => {
    if (criteria || hiddenButton) {
      columns.set(colId, element('filterColumn', {colId, hiddenButton}, criteria && xmlOf(criteria)));
    }
  };
  filters.forEach(filter => {
    const criteria = criteriaOf(filter);
    if (!criteria) lost++;
    add(filter[0], criteria);
  });
  newFilters.forEach(filter => {
    const criteria = newCriteriaOf(filter, dxfOf);
    const isHidden = filter[2] === 1;
    if (!criteria && !(isHidden && isEmpty(filter))) lost++;
    add(filter[1], criteria, isHidden ? 1 : undefined);
  });
  const children = [...columns.keys()].sort((a, b) => a - b).map(colId => columns.get(colId));
  return {xml: children.length || sort ? element('autoFilter', {ref}, children, sort) : undefined, lost};
};

// The filter of a view that a user made, as {xml, lost}
const viewFilterOf = (ref, view, {dxfOf, lookOf}) => {
  const [sort, ...others] = view.sorts;
  const sorted = sort && sortOf(sort, lookOf);
  const {xml = element('autoFilter', {ref}), lost} = filterOf(ref, view.filters, view.newFilters, sorted, dxfOf);
  return {xml, lost: lost + others.length + (sort && !sorted ? 1 : 0)};
};

const breaksOf = (tag, breaks, max, step) => {
  const list = [];
  for (let i = 0; i < breaks.length; i += step) list.push(element('brk', {id: breaks[i], max, man: 1}));
  return list.length ? element(tag, {count: list.length, manualBreakCount: list.length}, list) : undefined;
};

const scenariosOf = (scenarios, [current, show] = []) =>
  element(
    'scenarios',
    {current: current < scenarios.length ? current : undefined, show: show < scenarios.length ? show : undefined},
    scenarios.map(([locked, hidden, name, comment, user, ...cells]) =>
      element(
        'scenario',
        {
          name,
          locked: locked ? 1 : undefined,
          hidden: hidden ? 1 : undefined,
          count: cells.length,
          user: user || undefined,
          comment: comment || undefined,
        },
        cells.map(([row, col, val]) => element('inputCells', {r: colCache.encodeAddress(row + 1, Math.min(col, 255) + 1), val}))
      )
    )
  );

const passwordOf = number => number.toString(16).toUpperCase().padStart(4, '0');

const isOn = list => !!(list && list[0]);

const ERRORS = [
  'evalError',
  'emptyCellReference',
  'numberStoredAsText',
  'formulaRange',
  'formula',
  'twoDigitTextYear',
  'unlockedFormula',
  'listDataValidation',
];

const featuresOf = features => {
  const protectedRanges = [];
  const ignoredErrors = [];
  let lost = 0;
  features.forEach(([kind, ...values]) => {
    const sqref = values[values.length - 1].map(rangeOf).join(' ');
    if (!sqref) return;
    if (kind === 'ignored') {
      const attributes = {sqref};
      ERRORS.forEach((name, i) => (attributes[name] = values[0] & (1 << i) ? 1 : undefined));
      ignoredErrors.push(element('ignoredError', attributes));
    } else {
      const [password, hasUsers, name, users] = values;
      const securityDescriptor = hasUsers ? securityOf(users) : undefined;
      if (hasUsers && !securityDescriptor) lost++;
      const attributes = {password: password ? passwordOf(password) : undefined, sqref, name, securityDescriptor};
      protectedRanges.push(element('protectedRange', attributes));
    }
  });
  return {protectedRanges, ignoredErrors, lost};
};

// what the window shows, and ExcelJS does not know
const viewOf = ({view: [flags] = [], gridColor, isSelected}) => {
  if (flags === undefined) return undefined;
  const has = bit => (flags & (1 << bit)) !== 0;
  const attributes = {
    showFormulas: has(0) ? 1 : undefined,
    showZeros: has(4) ? undefined : 0,
    showOutlineSymbols: has(7) ? undefined : 0,
    defaultGridColor: has(5) ? undefined : 0,
    colorId: has(5) ? undefined : gridColor,
    tabSelected: isSelected ? 1 : undefined,
  };
  if (Object.values(attributes).every(value => value === undefined)) return undefined;
  return element('sheetViews', {}, element('sheetView', {...attributes, workbookViewId: 0}));
};

// how the sheet calculates and scrolls
const propertiesOf = ({options: [flags] = [], isFiltered}, hasFilter) => {
  if (flags === undefined) flags = 1;
  const is = bit => (flags & (1 << bit) ? 1 : undefined);
  const attributes = {
    syncHorizontal: is(12),
    syncVertical: is(13),
    transitionEvaluation: is(14),
    transitionEntry: is(15),
    filterMode: isFiltered && hasFilter ? 1 : undefined,
  };
  const children = [
    is(5) && element('outlinePr', {applyStyles: 1}),
    !is(0) && element('pageSetUpPr', {autoPageBreaks: 0}),
  ].filter(Boolean);
  if (!children.length && Object.values(attributes).every(value => value === undefined)) return undefined;
  return element('sheetPr', attributes, children);
};

// {elements, lost}: `ref` is the range of the filter, if there is one. `dxfOf` keeps a look of cells
// and gives its number, and `lookOf` does it for one of the list of the workbook
const sheetElements = (meta, more, ref, {dxfOf, lookOf}) => {
  const lost = [];
  // that of a query is a part of it, and it has a warning of its own
  const sorts = more.sorts.filter(([order]) => placeOf(order) !== IN_QUERY);
  const sorted = new Map();
  let badSorts = 0;
  sorts.forEach(sort => {
    const place = placeOf(sort[0]);
    const inTable = place === IN_TABLE;
    const hasPlace = place === IN_SHEET || inTable || (place === IN_FILTER && ref);
    const xml = hasPlace && !sorted.has(place) ? sortOf(sort, lookOf) : undefined;
    // each table has its own, and ./tables.js puts it there
    if (xml && !inTable) sorted.set(place, xml);
    // the strokes or the sound of Chinese letters are only one bit
    if (!xml || sort[0] & 4) badSorts++;
  });
  // Excel 97 has no range
  const isOld = meta.hasSort && sorts.every(([order]) => placeOf(order) === IN_TABLE);
  if (badSorts || isOld) lost.push(['sorts', badSorts || 1]);
  const newFilters = more.newFilters.filter(([table]) => table === NO_TABLE);
  const filter = ref
    ? filterOf(ref, more.filters, newFilters, sorted.get(IN_FILTER), dxfOf)
    : {lost: more.filters.length + newFilters.length};
  if (filter.lost) lost.push(['filterCriteria', filter.lost]);
  const {protectedRanges, ignoredErrors, lost: permissions} = featuresOf(more.features);
  if (permissions) lost.push(['permissions', permissions]);
  const watches = more.watches.map(([row, col]) => element('cellWatch', {r: rangeOf([row, row, col, col])}));
  const [flags = 12] = meta.pages || [];
  const elements = [
    propertiesOf(meta, !!ref),
    viewOf(meta),
    protectedRanges.length && element('protectedRanges', {}, protectedRanges),
    more.scenarios.length && scenariosOf(more.scenarios, meta.scenario),
    filter.xml,
    sorted.get(IN_SHEET),
    meta.pages &&
      (flags & 12) !== 12 &&
      element('headerFooter', {scaleWithDoc: flags & 4 ? undefined : 0, alignWithMargins: flags & 8 ? undefined : 0}),
    meta.colBreaks && breaksOf('colBreaks', meta.colBreaks, 1048575, meta.biff8 ? 3 : 1),
    watches.length && element('cellWatches', {}, watches),
    ignoredErrors.length && element('ignoredErrors', {}, ignoredErrors),
  ].filter(Boolean);
  return {elements, lost};
};

// what is not as Excel does it by itself
const calcOf = ({fullPrecision}, sheet) => {
  const [count = 100] = sheet.calcCount || [];
  const [delta = 0.001] = sheet.calcDelta || [];
  const isOff = list => !!list && list[0] === 0;
  const attributes = {
    calcMode: {0: 'manual', 2: 'autoNoTable'}[(sheet.calcMode || [])[0]],
    refMode: isOff(sheet.isA1) ? 'R1C1' : undefined,
    iterate: isOn(sheet.iterates) ? 1 : undefined,
    iterateCount: count === 100 ? undefined : count,
    iterateDelta: delta === 0.001 ? undefined : delta,
    fullPrecision: isOff(fullPrecision) ? 0 : undefined,
    calcOnSave: isOff(sheet.calculatesToSave) ? 0 : undefined,
  };
  return Object.values(attributes).some(value => value !== undefined) && element('calcPr', attributes);
};

// The lock of the workbook is not one of them: `workbookProtection` has it, as the attributes of the file
const workbookProtectionOf = ({protect, protectWindows, password, protectRevisions, revisionsPassword}) => {
  if (![protect, protectWindows, protectRevisions].some(isOn)) return undefined;
  return {
    ...(isOn(password) && {workbookPassword: passwordOf(password[0])}),
    ...(isOn(revisionsPassword) && {revisionsPassword: passwordOf(revisionsPassword[0])}),
    ...(isOn(protect) && {lockStructure: '1'}),
    ...(isOn(protectWindows) && {lockWindows: '1'}),
    ...(isOn(protectRevisions) && {lockRevision: '1'}),
  };
};

// `sheet` is the first one
const workbookElements = (meta, sheet) => {
  const {readOnly, readOnlyUser} = meta;
  const objects = {1: 'placeholders', 2: 'none'}[(meta.hideObjects || [])[0]];
  return [
    readOnly &&
      (readOnly[0] || readOnly[1]) &&
      element('fileSharing', {
        readOnlyRecommended: readOnly[0] ? 1 : undefined,
        userName: readOnlyUser || undefined,
        reservationPassword: readOnly[1] ? passwordOf(readOnly[1]) : undefined,
      }),
    (objects || isOn(meta.backup)) &&
      element('workbookPr', {showObjects: objects, backupFile: isOn(meta.backup) ? 1 : undefined}),
    calcOf(meta, sheet),
    meta.visible && element('oleSize', {ref: rangeOf(meta.visible)}),
  ].filter(Boolean);
};

const CUSTOM = {
  NAME: 'docProps/custom.xml',
  TYPE: 'application/vnd.openxmlformats-officedocument.custom-properties+xml',
  REL: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
  XMLNS: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
  VT: 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
  ID: '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}',
};
const KINDS = {2: 'i4', 3: 'i4', 5: 'r8', 11: 'bool', 64: 'filetime'};

// The properties that the user made, as a rel of the file. ExcelJS has no place for them
const userPropertiesOf = list => {
  const properties = list.map(([name, kind, value], i) => {
    if (kind === 64) {
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return '';
      value = date.toISOString();
    }
    const tag = `vt:${KINDS[kind] || 'lpwstr'}`;
    return element('property', {fmtid: CUSTOM.ID, pid: i + 2, name}, `<${tag}>${utils.xmlEncode(String(value))}</${tag}>`);
  });
  const xml = element('Properties', {xmlns: CUSTOM.XMLNS, 'xmlns:vt': CUSTOM.VT}, properties);
  const data = Buffer.from(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml}`);
  return {Id: 'rIdCustom', Type: CUSTOM.REL, part: {name: CUSTOM.NAME, contentType: CUSTOM.TYPE, data, rels: []}};
};

module.exports = {
  node,
  xmlOf,
  MOMENTS,
  criteriaOf,
  newCriteriaOf,
  isEmpty,
  sortOf,
  placeOf,
  breaksOf,
  viewFilterOf,
  IN_TABLE,
  IN_QUERY,
  sheetElements,
  workbookElements,
  workbookProtectionOf,
  userPropertiesOf,
  passwordOf,
};
