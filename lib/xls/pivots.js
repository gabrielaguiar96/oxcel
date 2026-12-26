// The pivot tables of an .xls as those of an .xlsx: a part for each, one for their data (a cache), and one
// for the rows of it. They go to `preserved`. The engine gives what native/src/xls_pivots.rs says, and
// nothing is calculated here.
/* eslint-disable no-bitwise */
const RelType = require('../xlsx/rel-type');
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const {element} = require('./xml');
const {rangeOf: placeOf, isKnown} = require('./links');
const {node, xmlOf, criteriaOf, MOMENTS} = require('./elements');

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';

const END = '</pivotCacheDefinition>';

// what a source is
const RANGE = 1;
const OUTSIDE = 2;
const RANGES = 4;

// Excel 2007
const NEW = 3;
const NO_VERSION = 0xff;

const AXES = {1: 'axisRow', 2: 'axisCol', 4: 'axisPage', 8: 'axisValues'};
const HAS_VALUES = 8;
const TOTALS = ['default', 'sum', 'countA', 'avg', 'max', 'min', 'product', 'count', 'stdDev', 'stdDevP', 'var', 'varP'];
const FUNCTIONS = ['sum', 'count', 'average', 'max', 'min', 'product', 'countNums', 'stdDev', 'stdDevp', 'var', 'varp'];
const SHOWS = [
  'normal',
  'difference',
  'percent',
  'percentDiff',
  'runTotal',
  'percentOfRow',
  'percentOfCol',
  'percentOfTotal',
  'index',
];
// the area of a look, where `normal` is what an .xlsx has without one
const AREAS = ['none', undefined, 'data', 'all', 'origin', 'button', 'topRight'];
const NO_ITEM = 0x7fff;
const NO_FIELD = -1;

// the item before the one of the cell, and the one after it
const OTHER_ITEMS = {0x7ffb: 1048828, 0x7ffc: 1048829};
const ALL_ITEMS = 0x7ffd;
// where the names of the values are, as a field of a reference
const VALUES = 4294967294;

// what a pivot table of Excel 2003 and before is in Excel 2007: each field in a column of its own
const OLD_OPTIONS = 0;
const OLD_STYLE = [0b110010, undefined];

// the filters of Excel 2007, by their number
const FILTERS = ['unknown', 'count', 'percent', 'sum'];
[
  'Equal',
  'NotEqual',
  'BeginsWith',
  'NotBeginsWith',
  'EndsWith',
  'NotEndsWith',
  'Contains',
  'NotContains',
  'GreaterThan',
  'GreaterThanOrEqual',
  'LessThan',
  'LessThanOrEqual',
  'Between',
  'NotBetween',
].forEach(name => FILTERS.push(`caption${name}`));
[
  'Equal',
  'NotEqual',
  'GreaterThan',
  'GreaterThanOrEqual',
  'LessThan',
  'LessThanOrEqual',
  'Between',
  'NotBetween',
].forEach(name => FILTERS.push(`value${name}`));
FILTERS.push('dateEqual', 'dateOlderThan', 'dateNewerThan', 'dateBetween');
const FIRST_MOMENT = FILTERS.length;
const TOMORROW = 8;
for (let i = TOMORROW; MOMENTS[i]; i++) FILTERS.push(MOMENTS[i]);
FILTERS.push('dateNotEqual', 'dateOlderThanOrEqual', 'dateNewerThanOrEqual', 'dateNotBetween');
const isMoment = type => type >= FIRST_MOMENT && !!MOMENTS[type - FIRST_MOMENT + TOMORROW];
const isByValue = name => /^(count|percent|sum|value.*)$/.test(name);
const TOP = 3;
const IS_TEXT = 6;
const PERCENT = 2;

// what Excel 2003 and before say if a field does not have the rest of its records
const USUAL = [0x0a00141e, -1, -1, 0, null];

const OWN_FILE = '\u0002';
const ALL_ROWS = [16383, 65535];

const FIRST_FORMAT = 164;

const bit = (flags, at) => (flags >>> at) & 1;
// an attribute that is usually off, and one that is usually on
const on = value => (value ? 1 : undefined);
const off = value => (value ? undefined : 0);
const orNothing = value => value || undefined;
const text = value => orNothing(utils.escapeCodes(value || ''));

const partOf = (name, kind, xml, rels = []) =>
  ({name, contentType: `${TYPE}${kind}+xml`, data: Buffer.from(HEAD + xml), rels});

const rangeOf = (top, left, bottom, right) => {
  const [from, to] = [left, right].map(col => colCache.n2l(col + 1));
  if (!top && ALL_ROWS.includes(bottom)) return `${from}:${to}`;
  const first = `${from}${top + 1}`;
  return top === bottom && left === right ? first : `${first}:${to}${bottom + 1}`;
};

class Pivots {
  // `sheetNames` has all the sheets of the workbook, `formats` its number formats: [id, code],
  // and `queries` its connections. `dxfOf` keeps a look and gives its number
  constructor(caches, sheetNames, {formats, queries, dxfOf}) {
    this.caches = caches;
    this.sheetNames = new Set(sheetNames.map(name => name.toLowerCase()));
    this.formats = new Map(formats.filter(([id]) => id >= FIRST_FORMAT));
    this.queries = queries;
    this.dxfOf = dxfOf;
    this.count = 0;
    // of other workbooks that are nowhere, and of what is not read of the sources
    this.places = 0;
    this.parts = 0;
    // those of the workbook, by their place in the list of the file
    this.used = new Map();
  }

  // The attributes of a range or a name with data, or undefined if it is not known. The other workbooks go
  // to `rels`
  rangeOf([how, what, file], rels) {
    const isRange = how === 'ref';
    const attributes = isRange ? {ref: rangeOf(what[0], what[2], what[1], what[3])} : {name: text(what)};
    if (!file) return isRange ? undefined : attributes;
    if (file.startsWith(OWN_FILE)) {
      const sheet = file.slice(1);
      return this.sheetNames.has(sheet.toLowerCase()) ? {...attributes, sheet: text(sheet)} : undefined;
    }
    const {sheet, target} = placeOf(file);
    if (isRange && !sheet) return undefined;
    if (!isKnown(target)) this.places++;
    // the first one is of the rows
    const Id = `rId${rels.length + 2}`;
    rels.push({Id, ...target, TargetMode: 'External'});
    return {...attributes, sheet: text(sheet), 'r:id': Id};
  }

  // The source of the data as {xml, rels}, or undefined if it is not known
  sourceOf({source: [kind, place, , , , id], flags}, more) {
    if (!place) return undefined;
    const rels = [];
    const sourceAs = (type, inside, others) => ({xml: element('cacheSource', {type, ...others}, inside), rels});
    if (kind === RANGE) {
      const range = this.rangeOf(place, rels);
      return range && sourceAs('worksheet', element('worksheetSource', range));
    }
    if (kind === RANGES) {
      const {pages, isAuto, ranges} = place;
      const all = ranges.map(([range]) => this.rangeOf(range, rels));
      if (!all.every(Boolean)) return undefined;
      return sourceAs('consolidation', element('consolidation', {autoPage: off(isAuto)}, [
        pages.length && element('pages', {count: pages.length}, pages.map(items =>
          element('page', {count: items.length}, items.map(name => element('pageItem', {name: text(name) || ''}))))),
        element('rangeSets', {count: all.length}, all.map((range, i) => {
          const [, ...items] = ranges[i];
          const attributes = {};
          items.forEach((item, at) => item >= 0 && (attributes[`i${at + 1}`] = item));
          return element('rangeSet', {...attributes, ...range});
        })),
      ]));
    }
    if (kind !== OUTSIDE) return undefined;
    const [query, lost] = place;
    const {more: options, asks, ole = [], tables, file} = more || {};
    const known = {...query, ...(options && {more: options, asks}), ...(ole.length && {ole}), tables, file};
    const before = this.queries.lost;
    const connectionId = this.queries.connectPivot(known, id, flags, bit(flags, 0));
    this.parts += lost + this.queries.lost - before;
    return connectionId && sourceAs('external', undefined, {connectionId});
  }

  // The data as {part, shown}, where `shown` has how many items each field has, or undefined if it is not
  // read. `view` is the first pivot table that uses it
  cacheOf(index, view) {
    if (!this.used.has(index)) this.used.set(index, this.newCache(index, view));
    return this.used.get(index);
  }

  newCache(index, {tag: [state] = [], how, query} = {}) {
    const cache = this.caches[index];
    if (!cache || cache.meta.isLost) return undefined;
    const {parts} = this;
    const items = cache.meta.formulas.map(([field, formula, area, filters]) => {
      const inside = this.areaOf(area, filters, cache.meta.shown);
      return inside && element('calculatedItem', {field: field < 0 ? undefined : field, formula: text(formula)}, inside);
    });
    const source = items.every(Boolean) && this.sourceOf(cache.meta, query);
    if (!source) {
      // all of it is lost, and not only a part
      this.parts = parts;
      return undefined;
    }
    const {flags, who, date, shown, records} = cache.meta;
    const [, , keeps, versions, real = null] = cache.meta.source;
    const [last, min, made] = versions.map(version => (version === NO_VERSION ? undefined : orNothing(version)));
    const hasRecords = bit(flags, 0) === 1;
    const number = index + 1;
    // Excel 2007 says it in one place, Excel 2002 in another
    const say = (at, own) => {
      if (real !== null) return bit(real, at);
      return state === undefined ? bit(flags, own) : bit(state, at);
    };
    const start = element(
      'pivotCacheDefinition',
      {
        xmlns: MAIN,
        'xmlns:r': RELATIONSHIPS,
        'r:id': hasRecords ? 'rId1' : undefined,
        invalid: on(say(1, 1)),
        saveData: off(hasRecords),
        refreshOnLoad: on(bit(flags, 2) || (how && bit(how[1], 3))),
        optimizeMemory: on(bit(flags, 3)),
        // without a word of Excel 2007, the old place counts if the other one says no
        enableRefresh: off(say(0, 5) || (real === null && bit(flags, 5))),
        refreshedBy: text(who),
        refreshedDate: date,
        backgroundQuery: on(bit(flags, 4)),
        missingItemsLimit: keeps < 0 ? undefined : keeps,
        createdVersion: made,
        refreshedVersion: last,
        minRefreshableVersion: min,
        recordCount: hasRecords ? records : undefined,
        // Excel does the same with an old pivot table when it saves it as .xlsx
        upgradeOnRefresh: on(!(made >= NEW)),
      },
      source.xml,
      `<cacheFields count="${shown.length}">`
    ).slice(0, -END.length);
    const {rels} = source;
    if (hasRecords) {
      const head = `<pivotCacheRecords xmlns="${MAIN}" count="${records}">`;
      const part = partOf(`xl/pivotCache/pivotCacheRecords${number}.xml`, 'pivotCacheRecords', '');
      part.data = Buffer.concat([Buffer.from(HEAD + head), cache.records, Buffer.from('</pivotCacheRecords>')]);
      rels.push({Id: 'rId1', Type: RelType.PivotCacheRecords, part});
    }
    const calculated = items.length ? element('calculatedItems', {count: items.length}, items) : '';
    const part = partOf(`xl/pivotCache/pivotCacheDefinition${number}.xml`, 'pivotCacheDefinition', '', rels);
    const end = `</cacheFields>${calculated}${END}`;
    part.data = Buffer.concat([Buffer.from(HEAD + start), cache.fields, Buffer.from(end)]);
    return {part, shown};
  }

  // The pivot tables of a sheet, and what is not read: {rels, notRead}
  add(views) {
    const names = new Set();
    const rels = [];
    views.forEach(view => {
      const key = view.name.toLowerCase();
      if (names.has(key) || !this.fits(view)) return;
      names.add(key);
      this.count++;
      const {part: cache} = this.cacheOf(view.cache, view);
      const filters = view.new.filters.map(filter => this.filterOf(filter)).filter(Boolean);
      const formats = {};
      const formatOf = id => {
        if (this.formats.has(id)) formats[id] = this.formats.get(id);
        return id && (id < FIRST_FORMAT || this.formats.has(id)) ? id : undefined;
      };
      const part = partOf(
        `xl/pivotTables/pivotTable${this.count}.xml`,
        'pivotTable',
        this.viewOf(view, formatOf, filters),
        [{Id: 'rId1', Type: RelType.PivotCacheDefinition, part: cache}]
      );
      if (Object.keys(formats).length) part.numFmts = formats;
      rels.push({Id: `rIdPivot${this.count}`, Type: RelType.PivotTable, part});
    });
    return {rels, notRead: [['pivotTables', views.length - rels.length], ...this.notRead()]};
  }

  // what is not read since the last time
  notRead() {
    const list = [['externalPlaces', this.places], ['pivotParts', this.parts]];
    this.places = 0;
    this.parts = 0;
    return list;
  }

  // Whether a pivot table and its data have the same fields and items
  fits(view) {
    const {fields, pages, values} = view;
    const cache = this.cacheOf(view.cache, view);
    if (!cache || cache.shown.length !== fields.length) return false;
    return (
      fields.every(([, , , , , end], i) => end <= cache.shown[i]) &&
      pages.every(([field, item]) => item === ALL_ITEMS || item < fields[field][4]) &&
      values.every(([, total, shows, base, item]) => {
        if (!FUNCTIONS[total] || !SHOWS[shows]) return false;
        if (shows < 1 || shows > 4) return true;
        return !!fields[base] && (shows === 4 || !!OTHER_ITEMS[item] || item < fields[base][4]);
      })
    );
  }

  // A filter of a field, or undefined if it is not known. MS-XLS 2.4.273.82
  filterOf([id, fld, property, type, measure, kind, count, how, ...texts]) {
    const [name, description, one, two, ...operands] = texts;
    const known = FILTERS[type];
    let criteria;
    if (isMoment(type)) {
      criteria = node('dynamicFilter', {type: known});
    } else if (kind === TOP) {
      const [by, isTop, val] = how;
      criteria = node('top10', {top: off(isTop), percent: on(by === PERCENT), val, filterVal: val});
    } else {
      const [isOr, ...conditions] = how;
      const values = conditions
        .slice(0, count)
        .map(([is, operator, value], i) => {
          // blank and not blank have no value
          if (is > IS_TEXT) return [is];
          return is && operator >= 1 && operator <= 6 ? [operator, is === IS_TEXT ? operands[i] : value] : undefined;
        });
      criteria = values.every(Boolean) ? criteriaOf([0, isOr, ...values]) : undefined;
    }
    if (!type || !known || !criteria) {
      this.parts++;
      return undefined;
    }
    const isLabel = known.startsWith('caption');
    return element(
      'filter',
      {
        fld,
        mpFld: isLabel && property >= 0 ? property : undefined,
        type: known,
        evalOrder: -1,
        id,
        iMeasureFld: isByValue(known) && measure >= 0 ? measure : undefined,
        name: text(name),
        description: text(description),
        stringValue1: isLabel ? text(one) : undefined,
        stringValue2: isLabel ? text(two) : undefined,
      },
      element('autoFilter', {ref: 'A1'}, element('filterColumn', {colId: 0}, xmlOf(criteria)))
    );
  }

  viewOf(view, formatOf, filters) {
    const {flags, values, pages, how: [created, options] = [], tag = [], print: [printed = 0, look, grand] = []} = view;
    const [firstHeaderRow, firstDataRow, firstDataCol] = view.start;
    const [, , , , , rowPageCount, colPageCount, wrap, shows, , , , ...texts] = view.more;
    const [error, missing, name, pageStyle, tableStyle, vacatedStyle] = texts;
    const [, future = 0, updated, minimum] = tag;
    const [axis, position] = view.where;
    const autoFormatId = look === undefined || look === 1 ? view.format : look;
    const hasOptions = options !== undefined;
    const {options: more = OLD_OPTIONS, style: [style, styleName] = OLD_STYLE, rowName, colName} = view.new;
    const {names} = this.caches[view.cache].meta;
    const newFields = new Map();
    view.new.fields.forEach(([field, isWithoutList, bits, count, sort]) => {
      const known = newFields.get(field) || {};
      newFields.set(field, {
        isWithoutList: isWithoutList || known.isWithoutList,
        bits: bits === null ? known.bits : bits,
        count: count === null ? known.count : count,
        sort: sort || known.sort,
      });
    });
    const list = (tag_, items) => items.length && element(tag_, {count: items.length}, items);
    const axisOf = (tag_, fields) => list(tag_, fields.map(x => element('field', {x})));
    const lines = (tag_, count, xml) => count && `<${tag_} count="${count}">${xml}</${tag_}>`;
    return element(
      'pivotTableDefinition',
      {
        xmlns: MAIN,
        name: text(view.name),
        // the one that it has in the end is written later
        cacheId: view.cache + 1,
        dataOnRows: on(axis === 1),
        dataPosition: position < 0 ? undefined : position,
        autoFormatId: autoFormatId === 1 ? undefined : autoFormatId,
        applyNumberFormats: bit(flags, 4),
        applyBorderFormats: bit(flags, 7),
        applyFontFormats: bit(flags, 5),
        applyPatternFormats: bit(flags, 8),
        applyAlignmentFormats: bit(flags, 6),
        applyWidthHeightFormats: bit(flags, 9),
        dataCaption: text(view.data) || 'Data',
        grandTotalCaption: text(grand),
        errorCaption: text(error),
        showError: on(bit(shows, 5)),
        missingCaption: text(missing),
        showMissing: off(bit(shows, 6)),
        pageStyle: text(pageStyle),
        pivotTableStyle: text(tableStyle),
        vacatedStyle: text(vacatedStyle),
        tag: text(name),
        updatedVersion: orNothing(updated),
        minRefreshableVersion: orNothing(minimum),
        showItems: off(hasOptions && bit(options, 0)),
        editData: on(hasOptions && bit(options, 1)),
        disableFieldList: on(hasOptions && bit(options, 2)),
        showCalcMbrs: off(!hasOptions || !bit(options, 4)),
        visualTotals: off(!hasOptions || !bit(options, 5)),
        showMultipleLabel: off(hasOptions && bit(options, 6)),
        showDataDropDown: off(!hasOptions || !bit(options, 8)),
        showMemberPropertyTips: off(bit(more, 22)),
        showDrill: off(!bit(more, 20)),
        printDrill: on(bit(more, 21)),
        showDataTips: off(!bit(more, 23)),
        enableWizard: off(bit(shows, 0)),
        enableDrill: off(bit(shows, 1)),
        enableFieldProperties: off(bit(shows, 2)),
        preserveFormatting: off(bit(shows, 3)),
        useAutoFormatting: on(bit(flags, 3)),
        pageWrap: orNothing((wrap >> 1) & 255),
        pageOverThenDown: on(bit(wrap, 0)),
        subtotalHiddenItems: on(bit(shows, 7)),
        rowGrandTotals: off(bit(flags, 0)),
        colGrandTotals: off(bit(flags, 1)),
        fieldPrintTitles: on(bit(printed, 1)),
        itemPrintTitles: on(bit(printed, 5)),
        mergeItem: on(bit(shows, 4)),
        showDropZones: off(!bit(future, 0)),
        createdVersion: orNothing(created),
        indent: (more >>> 24) & 127,
        showHeaders: off(!bit(more, 31)),
        compact: off(bit(more, 0)),
        compactData: off(bit(more, 3)),
        outline: on(bit(more, 1)),
        outlineData: on(bit(more, 2)),
        published: on(bit(more, 5)),
        gridDropZones: on(!bit(more, 4)),
        immersive: off(!bit(more, 6)),
        multipleFieldFilters: off(!bit(more, 7)),
        fieldListSortAscending: on(bit(more, 8)),
        customListSort: off(!bit(more, 10)),
        rowHeaderCaption: text(rowName),
        colHeaderCaption: text(colName),
      },
      element('location', {
        ref: rangeOf(...view.ref),
        firstHeaderRow,
        firstDataRow,
        firstDataCol,
        rowPageCount: orNothing(rowPageCount),
        colPageCount: orNothing(colPageCount),
      }),
      list('pivotFields', view.fields.map((field, i) =>
        this.fieldOf(field, {view, formatOf, more: newFields.get(names[i])}))),
      axisOf('rowFields', view.rows),
      lines('rowItems', view.lines[0], view.rowItems),
      axisOf('colFields', view.cols),
      lines('colItems', view.lines[1], view.colItems),
      list('pageFields', pages.map(([fld, item]) =>
        element('pageField', {fld, item: item === ALL_ITEMS ? undefined : item, hier: 0}))),
      list('dataFields', values.map(([fld, total, how, baseField, baseItem, format, caption]) =>
        element('dataField', {
          name: text(caption),
          fld,
          subtotal: total ? FUNCTIONS[total] : undefined,
          showDataAs: how ? SHOWS[how] : undefined,
          baseField,
          baseItem: how >= 1 && how <= 3 ? OTHER_ITEMS[baseItem] || baseItem : baseItem & 0x7fff,
          numFmtId: formatOf(format),
        }))),
      list('formats', view.formats.map(format => this.lookOf(format, view)).filter(Boolean)),
      element('pivotTableStyleInfo', {
        name: text(styleName),
        showRowHeaders: bit(style, 4),
        showColHeaders: bit(style, 5),
        showRowStripes: bit(style, 2),
        showColStripes: bit(style, 3),
        showLastColumn: bit(style, 1),
      }),
      list('filters', filters)
    );
  }

  // A part of the table, or undefined if it is of nothing that is there. MS-XLS 2.4.301
  areaOf([position, field, flags, part], filters, shown) {
    const type = (flags >> 4) & 15;
    const isOfData = bit(flags, 14) === 1;
    const isThere = at => !isOfData || at < shown.length;
    const isGood = filters.every(([at, , , items]) =>
      isThere(at) && (!isOfData || at < 0 || items.every(item => item === NO_ITEM || item < shown[at])));
    if (type >= AREAS.length || !isGood || !isThere(field)) {
      this.parts++;
      return undefined;
    }
    const references = filters.map(([at, isSelected, totals, items]) => {
      const attributes = {
        field: at < 0 ? VALUES : at,
        count: items.length,
        selected: off(isSelected),
      };
      TOTALS.forEach((total, i) => (attributes[`${total}Subtotal`] = on(bit(totals, i + 1))));
      // an .xlsx does not say if the items are in it too
      if (totals & 0x1ffe && totals & 1) this.parts++;
      return element('reference', attributes, items.map(v => element('x', {v: v === NO_ITEM ? 1048832 : v})));
    });
    return element('pivotArea', {
      field: field === NO_FIELD ? undefined : field,
      type: AREAS[type],
      dataOnly: off(bit(flags, 9)),
      labelOnly: on(bit(flags, 10)),
      grandRow: on(bit(flags, 11)),
      grandCol: on(bit(flags, 12)),
      cacheIndex: on(isOfData),
      outline: off(bit(flags, 17)),
      offset: part && rangeOf(part[0], part[2], part[1], part[3]),
      collapsedLevelsAreSubtotals: on(bit(flags, 16)),
      axis: AXES[flags & 15],
      fieldPosition: position < 0 ? undefined : position,
    }, references.length && element('references', {count: references.length}, references));
  }

  // The look of a part of the table
  lookOf([how, area, filters, look], view) {
    const inside = this.areaOf(area, filters, this.cacheOf(view.cache).shown);
    const attributes = {action: how ? undefined : 'blank', dxfId: how ? this.dxfOf(look) : undefined};
    return inside && element('format', attributes, inside);
  }

  fieldOf([axis, totals, caption, items, count, , ...rest], {view, formatOf, more = {}}) {
    const [flags, sort, show, format, totalsCaption] = rest[0] === null ? USUAL : rest;
    const valueCount = view.values.length;
    const {isWithoutList, bits = 0, count: itemCount = flags >>> 24, sort: scope} = more;
    const attributes = {
      name: text(caption),
      axis: AXES[axis & 7],
      dataField: on(axis & HAS_VALUES),
      subtotalCaption: text(totalsCaption),
      showDropDowns: off(!isWithoutList),
      compact: off(bit(bits, 3)),
      numFmtId: formatOf(format),
      outline: off(bit(flags, 21)),
      subtotalTop: off(bit(flags, 23)),
      dragToRow: off(bit(flags, 1)),
      dragToCol: off(bit(flags, 2)),
      dragToPage: off(bit(flags, 3)),
      dragToData: off(!bit(flags, 5)),
      dragOff: off(bit(flags, 4)),
      showAll: off(bit(flags, 0)),
      insertBlankRow: on(bit(flags, 22)),
      serverField: on(bit(flags, 7)),
      insertPageBreak: on(bit(flags, 14)),
      autoShow: on(bit(flags, 11)),
      topAutoShow: off(bit(flags, 12)),
      hideNewItems: on(bit(flags, 15)),
      includeNewItemsInFilter: on(!bit(bits, 5)),
      itemPageCount: itemCount === 10 ? undefined : itemCount,
      sortType: bit(flags, 9) ? ['descending', 'ascending'][bit(flags, 10)] : undefined,
      nonAutoSortDefault: on(bit(bits, 4)),
      rankBy: bit(flags, 11) && show >= 0 && show < valueCount ? show : undefined,
    };
    TOTALS.forEach((total, i) => {
      if (i === 0) attributes.defaultSubtotal = off(bit(totals, 0));
      else attributes[`${total}Subtotal`] = on(bit(totals, i));
    });
    // Excel 2007 also sorts by a part of the values
    const area = bit(flags, 9) && scope && this.areaOf(...scope, this.cacheOf(view.cache).shown);
    const isSorted = bit(flags, 9) && sort >= 0 && sort < valueCount;
    return element(
      'pivotField',
      attributes,
      count && `<items count="${count}">${items}</items>`,
      area ? element('autoSortScope', {}, area) : isSorted && element('autoSortScope', {},
        element('pivotArea', {dataOnly: 0, outline: 0, fieldPosition: 0},
          element('references', {count: 1},
            element('reference', {field: VALUES, count: 1, selected: 0}, element('x', {v: sort})))))
    );
  }

  // The data of the pivot tables as `preserved` of a workbook has it, and what is not read: {caches, notRead}.
  // `isAll` is false if some of the pivot tables are damaged, and nobody knows what their data was
  finish(isAll) {
    // no pivot table uses it, but it is in the file
    let lost = 0;
    this.caches.forEach((_cache, index) => {
      if (!isAll || this.used.has(index)) return;
      const cache = this.newCache(index);
      if (cache) this.used.set(index, {...cache, isAlone: true});
      else lost++;
    });
    const caches = [...this.used]
      .filter(([, cache]) => cache && cache.part)
      .sort(([a], [b]) => a - b)
      .map(([index, {part, isAlone}]) => ({cacheId: index + 1, part, ...(isAlone && {isAlone})}));
    return {caches, notRead: [['pivotCaches', lost], ...this.notRead()]};
  }
}

module.exports = {Pivots};
