// What an .xls has and ExcelJS does not model, as the elements of an .xlsx. A sheet and the workbook
// keep them in `preserved.elements`. See ../xlsx/preserve-read.js
/* eslint-disable no-bitwise */
const colCache = require('../utils/col-cache');
const {element} = require('./xml');
const {ICONS} = require('./rules');

const COMPARISONS = [undefined, 'lessThan', undefined, 'lessThanOrEqual', 'greaterThan', 'notEqual', 'greaterThanOrEqual'];
const BLANK = 12;
const NOT_BLANK = 14;

const customOf = value => {
  if (!value) return '';
  const [operator, operand] = value;
  if (operator === NOT_BLANK) return element('customFilter', {operator: 'notEqual', val: ' '});
  if (operator === BLANK) return element('customFilter', {val: ''});
  return element('customFilter', {operator: COMPARISONS[operator], val: operand});
};

// The values of a column that a filter shows, or undefined if there is nothing to say
const columnOf = ([, flags, ...values]) => {
  const [one, two] = values;
  if (flags & 16) {
    // it also has the value that this comes to
    return element('top10', {top: flags & 32 ? undefined : 0, percent: flags & 64 ? 1 : undefined, val: flags >> 7, filterVal: one ? one[1] : undefined});
  }
  if (!one && !two) return undefined;
  const isOr = (flags & 3) === 1;
  const list = values.filter(Boolean);
  // what the user picks from the list
  if ((list.length === 1 || isOr) && list.every(([operator]) => operator === 2 || operator === BLANK)) {
    const texts = list.filter(([operator]) => operator !== BLANK);
    const isBlank = texts.length < list.length;
    if (!texts.some(([, text]) => /[*?]/.test(text))) {
      return element('filters', {blank: isBlank ? 1 : undefined}, texts.map(([, val]) => element('filter', {val})));
    }
  }
  return element('customFilters', {and: list.length > 1 && !isOr ? 1 : undefined}, list.map(customOf));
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
const newColumnOf = ([, , kind, moment, iconSet, iconId, ...values]) => {
  if (kind === 3) return iconSet < 0 ? element('iconFilter', {iconSet: ICONS[0]}) : ICONS[iconSet] && element('iconFilter', {iconSet: ICONS[iconSet], iconId});
  // the color of cells or of fonts
  if (kind) return undefined;
  if (moment) return MOMENTS[moment] && element('dynamicFilter', {type: MOMENTS[moment]});
  if (!values.length || values.includes(null)) return undefined;
  const isBlank = values.some(([operator]) => operator === BLANK);
  const children = values.map(value => {
    const [unit, ...date] = value;
    if (value.length === 2) return unit === BLANK ? '' : element('filter', {val: value[1]});
    const attributes = {};
    UNITS.slice(0, unit + 1).forEach((name, i) => (attributes[name] = date[i]));
    return element('dateGroupItem', {...attributes, dateTimeGrouping: UNITS[Math.min(unit, 5)]});
  });
  return element('filters', {blank: isBlank ? 1 : undefined}, children);
};

// {xml, lost}
const filterOf = (ref, {filters, newFilters}) => {
  const columns = new Map();
  let lost = 0;
  filters.forEach(filter => {
    const xml = columnOf(filter);
    if (xml) columns.set(filter[0], xml);
    else lost++;
  });
  newFilters.forEach(filter => {
    const xml = newColumnOf(filter);
    if (xml) columns.set(filter[0], xml);
    else lost++;
  });
  const children = [...columns.keys()].sort((a, b) => a - b).map(colId => element('filterColumn', {colId}, columns.get(colId)));
  return {xml: children.length ? element('autoFilter', {ref}, children) : undefined, lost};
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

// {elements, lost}: `ref` is the range of the filter, if there is one
const sheetElements = (meta, more, ref) => {
  const {xml, lost} = ref ? filterOf(ref, more) : {lost: more.filters.length + more.newFilters.length};
  const [flags = 12] = meta.pages || [];
  const elements = [
    isOn(meta.password) && isOn(meta.protect) && element('sheetProtection', {password: passwordOf(meta.password[0])}),
    more.scenarios.length && scenariosOf(more.scenarios, meta.scenario),
    xml,
    meta.pages && (flags & 12) !== 12 &&
      element('headerFooter', {scaleWithDoc: flags & 4 ? undefined : 0, alignWithMargins: flags & 8 ? undefined : 0}),
    meta.colBreaks && breaksOf('colBreaks', meta.colBreaks, 1048575, meta.biff8 ? 3 : 1),
  ].filter(Boolean);
  return {elements, lost};
};

const workbookElements = ({protect, protectWindows, password, readOnly, readOnlyUser}) =>
  [
    readOnly &&
      (readOnly[0] || readOnly[1]) &&
      element('fileSharing', {
        readOnlyRecommended: readOnly[0] ? 1 : undefined,
        userName: readOnlyUser || undefined,
        reservationPassword: readOnly[1] ? passwordOf(readOnly[1]) : undefined,
      }),
    (isOn(protect) || isOn(protectWindows)) &&
      element('workbookProtection', {
        workbookPassword: isOn(password) ? passwordOf(password[0]) : undefined,
        lockStructure: isOn(protect) ? 1 : undefined,
        lockWindows: isOn(protectWindows) ? 1 : undefined,
      }),
  ].filter(Boolean);

module.exports = {sheetElements, workbookElements};
