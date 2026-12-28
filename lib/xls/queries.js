// The ranges of an .xls that come from a page, a text file or a database, as those of an .xlsx: a
// connection of the workbook, and a query of the sheet or of a table that uses it. They go to
// `preserved`. The engine gives what native/src/xls_queries.rs says. Nothing is opened or run.
/* eslint-disable no-bitwise */
const RelType = require('../xlsx/rel-type');
const utils = require('../utils/utils');
const {sortOf} = require('./elements');
const {element} = require('./xml');

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';

// what a source is
const DATABASE = 1;
const PAGE = 4;
const OLE_DB = 5;
const TEXT = 6;

const CREDENTIALS = [undefined, 'none', 'stored', 'prompt'];
const LOOKS_OF_PAGE = [undefined, undefined, 'rtf', 'all'];
const FILES = ['mac', undefined, 'dos', undefined];
const QUOTES = [undefined, 'singleQuote', 'none', undefined];
const COLUMNS = [undefined, 'text', 'MDY', 'DMY', 'YMD', 'MYD', 'DYM', 'YDM', 'skip', 'EMD'];
// the program that a query needs, from that of Excel 97 on
const VERSIONS = {10: 1, 11: 2, 12: 3, 14: 4, 15: 5};

const CUBE = 1;

const bit = (flags, at) => (flags >> at) & 1;
// an attribute that is usually off, and one that is usually on
const on = value => (value ? 1 : undefined);
const off = value => (value ? undefined : 0);
const orNothing = value => value || undefined;
// a text where _x000D_ is the character with that number
const text = value => orNothing(utils.escapeCodes(value || ''));

const partOf = (name, kind, xml) =>
  ({name, contentType: `${TYPE}${kind}+xml`, data: Buffer.from(HEAD + xml), rels: []});

// 1,"Prices",3: a table of a page by its place or by its name
const TABLES = /(?:"((?:[^"]|"")*)"|([^,"]*))(?:,|$)/y;

const tablesOf = list => {
  const tables = [];
  TABLES.lastIndex = 0;
  while (TABLES.lastIndex < list.length) {
    const [, quoted, plain] = TABLES.exec(list) || [];
    if (quoted === undefined && plain === undefined) return undefined;
    const name = quoted === undefined ? plain.trim() : quoted.replace(/""/g, '"');
    if (quoted === undefined && /^\d{1,9}$/.test(name)) tables.push(element('x', {v: Number(name)}));
    else if (name) tables.push(element('s', {v: text(name)}));
  }
  return tables;
};

// Whether its characters have a number that only Excel knows, and not one of the three of old
const hasOwnCharacters = ([flags]) => bit(flags, 15) === 1 && ((flags >> 5) & 0x3ff) > 2;

const textOf = ([flags, firstRow, delimiters, decimal, thousands, columns, file]) => {
  const fields = [];
  for (let i = 0; i < columns.length; i += 2) {
    fields.push(element('textField', {type: COLUMNS[columns[i]], position: orNothing(columns[i + 1])}));
  }
  const attributes = {
    prompt: off(bit(flags, 4)),
    fileType: FILES[(flags >> 2) & 3],
    firstRow: firstRow > 1 ? firstRow : undefined,
    sourceFile: text(file),
    delimited: off(bit(flags, 1)),
    decimal: String.fromCharCode(decimal || 46),
    thousands: String.fromCharCode(thousands || 44),
    tab: off(bit(delimiters, 0)),
    space: on(bit(delimiters, 1)),
    comma: on(bit(delimiters, 2)),
    semicolon: on(bit(delimiters, 3)),
    consecutive: on(bit(delimiters, 5)),
    qualifier: QUOTES[(delimiters >> 6) & 3],
    delimiter: bit(delimiters, 4) ? String.fromCharCode((delimiters >> 8) & 0xffff) : undefined,
  };
  return element('textPr', attributes, fields.length && element('textFields', {count: fields.length}, fields));
};

const parameterOf = ([name, sqlType, flags, kind, value], asks, sheetOf) => {
  const attributes = {name: text(name), sqlType: orNothing(sqlType), refreshOnChange: on(bit(asks, 3))};
  const how = flags & 3;
  if (!how) attributes.prompt = text(value);
  else if (how === 1) {
    attributes.parameterType = 'value';
    attributes[{1: 'double', 2: 'string', 4: 'boolean'}[kind] || 'integer'] = kind === 2 ? utils.escapeCodes(value) : value;
  } else {
    attributes.parameterType = 'cell';
    attributes.cell = sheetOf(value);
  }
  return element('parameter', attributes);
};

// The name that Excel gives to the range of a query
const nameOf = name => name.replace(/[^\p{L}\p{N}_.\\?]/gu, '_').replace(/^_/, '').toLowerCase();

const quotedSheet = name => `'${name.replace(/'/g, '\'\'')}'!`;

class Queries {
  constructor(connections) {
    this.known = connections;
    this.byTarget = new Map();
    connections.forEach(connection => {
      const {target} = connection;
      if (typeof target === 'string') this.byTarget.set(target.toLowerCase(), connection);
      // the data of a pivot table
      else if (Array.isArray(target)) this.byTarget.set(target[0], connection);
    });
    this.used = new Set();
    this.list = [];
    this.names = new Map();
    this.count = 0;
    // parts of queries, and connections
    this.lost = 0;
    this.gone = 0;
  }

  // Two connections cannot have the same name
  freeName(name) {
    const key = one => one.toLowerCase();
    let free = name;
    while (this.names.has(key(free))) {
      const next = this.names.get(key(name)) + 1;
      this.names.set(key(name), next);
      free = `${name} (${next})`;
    }
    this.names.set(key(free), 1);
    return free;
  }

  // The number of a new connection. `query` is a query or a connection without one, and `known` is what
  // Excel 2007 says of it
  connect(query, known, {name, background, onLoad, saveData, savePassword, onlyTables, sheetName}) {
    const {kind, texts, params, ole, more = [], asks = [], tables, file} = query;
    const [command, connection, url, post, saved] = texts;
    const [, state, options = 0, refreshedVersion = 0, minimum, interval, look] = more;
    const {places, reconnect, about, signOn, credentials, flags = 0, rows} = {...query, ...known};
    const [editPage, sourceFile, odcFile] = places.map((place, i) => place || query.places[i]);
    const mainOf = isLocal => (ole.find(([local]) => local === isLocal) || [])[1];
    const local = mainOf(1);
    const children = [];
    if ([DATABASE, OLE_DB].includes(kind) || connection || command) {
      const type = options & 7;
      children.push(element('dbPr', {
        connection: text(connection || mainOf(0)) || '',
        command: text(command),
        serverCommand: text(saved),
        commandType: kind === OLE_DB && type && type !== 2 ? type : undefined,
      }));
      if (kind === OLE_DB && (type === CUBE || local)) {
        children.push(element('olapPr', {
          local: on(bit(options, 3)),
          localConnection: text(local),
          localRefresh: off(!bit(options, 4)),
          sendLocale: on(bit(options, 5)),
          rowDrillCount: orNothing(rows),
          serverFill: off(bit(options, 7)),
          serverNumberFormat: off(bit(options, 6)),
          serverFont: off(bit(options, 9)),
          serverFontColor: off(bit(options, 8)),
        }));
      }
    }
    if (kind === PAGE) {
      const list = tables && tablesOf(tables);
      if (tables && !list) this.lost++;
      children.push(element('webPr', {
        xml: on(bit(state, 7)),
        sourceData: on(bit(state, 2)),
        parsePre: on(bit(options, 0)),
        consecutive: on(bit(options, 1)),
        firstRow: on(bit(options, 2)),
        xl97: on(bit(options, 3)),
        textDates: on(bit(options, 4)),
        xl2000: on(bit(options, 5)),
        url: text(url),
        post: text(post),
        htmlTables: on(onlyTables),
        htmlFormat: LOOKS_OF_PAGE[look],
        editPage: text(editPage),
      }, list && list.length && element('tables', {count: list.length}, list)));
    }
    if (kind === TEXT && file) {
      children.push(textOf(file));
      if (hasOwnCharacters(file)) this.lost++;
    }
    if (params.length) {
      const isLoose = cell => /^\$?[A-Z]{1,3}\$?\d+(:|$)/.test(cell);
      const sheetOf = cell => (isLoose(cell) ? quotedSheet(sheetName) + cell : cell);
      const parameters = params.map((param, i) => {
        const [, , how, , value] = param;
        if (value === null) return '';
        if (sheetName !== undefined || (how & 3) !== 2 || !isLoose(value)) return parameterOf(param, asks[i], sheetOf);
        // a pivot table that does not say which sheet
        this.lost++;
        return '';
      });
      const count = parameters.filter(Boolean).length;
      if (count) children.push(element('parameters', {count}, parameters));
    }
    const id = this.list.length + 1;
    this.list.push(element('connection', {
      id,
      sourceFile: text(sourceFile),
      odcFile: text(odcFile),
      keepAlive: on(bit(state, 0)),
      interval: orNothing(interval),
      name: text(this.freeName(name)),
      description: text(about),
      type: kind,
      reconnectionMethod: reconnect === 1 || reconnect === 2 ? reconnect + 1 : undefined,
      refreshedVersion,
      minRefreshableVersion: orNothing(minimum),
      savePassword: on(savePassword),
      new: on(bit(state, 1)),
      deleted: on(bit(flags, 3) && known),
      onlyUseConnectionFile: on(bit(flags, 5) && known),
      background: on(background),
      refreshOnLoad: on(onLoad),
      saveData: on(saveData),
      credentials: CREDENTIALS[credentials],
      singleSignOnId: text(signOn),
    }, children));
    return id;
  }

  // The number of the connection of the data of a pivot table, or undefined if it is a cube. `id` is the
  // number of the data, and `flags` and `hasRows` are of it
  connectPivot(query, id, flags, hasRows) {
    const known = this.byTarget.get(id);
    const {kind, source, more = known ? known.more : []} = query;
    if (kind === OLE_DB && (more[2] & 7) === CUBE) return undefined;
    this.used.add(known);
    const say = (at, other) => (known ? bit(known.flags, at) : other);
    return this.connect({...query, more}, known, {
      name: (known && known.name) || 'Connection',
      background: say(6, bit(flags, 4)),
      onLoad: say(7, bit(flags, 2)),
      saveData: say(8, hasRows),
      savePassword: bit(source, 7),
      onlyTables: bit(source, 8),
    });
  }

  // The queries of a sheet: [{index, name, table, rel(columns)}], where `table` is the number of one or 0,
  // and `columns` are those of the table if the query is in one. `hasName` says if the workbook has a name
  // for the range of a query, and `sorts` are those of the queries
  add(sheetName, queries, sorts, hasName) {
    const names = new Set();
    const sortOfQuery = new Map(sorts.map(sort => [sort[1], sort]));
    const read = [];
    queries.forEach((query, i) => {
      if (!query) return;
      const {name, flags, source, refresh} = query;
      const known = this.byTarget.get(`${sheetName}!${name}`.toLowerCase());
      if (names.has(name.toLowerCase())) {
        this.lost++;
        return;
      }
      names.add(name.toLowerCase());
      this.used.add(known);
      const say = (at, other) => (known ? bit(known.flags, at) : other);
      const connectionId = this.connect(query, known, {
        name: (known && known.name) || name,
        background: say(6, bit(flags, 3)),
        onLoad: say(7, bit(flags, 5)),
        saveData: say(8, bit(flags, 9)),
        savePassword: bit(source, 7),
        onlyTables: bit(source, 8),
        sheetName,
      });
      if (!hasName(nameOf(name))) {
        this.lost++;
        return;
      }
      const {xml, lost} = this.refreshOf(query, sortOfQuery.get(i));
      this.lost += lost;
      const rel = columns => {
        this.count++;
        const part = partOf(
          `xl/queryTables/queryTable${this.count}.xml`,
          'queryTable',
          this.queryTable(query, connectionId, xml(columns))
        );
        return {Id: `rIdQuery${this.count}`, Type: RelType.QueryTable, part};
      };
      read.push({table: refresh ? refresh[6] : 0, area: refresh && refresh[0], rel});
    });
    return read;
  }

  queryTable({name, flags, format, formats, layout = 3}, connectionId, refresh) {
    let growShrinkType = bit(flags, 6) ? undefined : 'insertClear';
    if (bit(flags, 13)) growShrinkType = 'overwriteClear';
    return element('queryTable', {
      xmlns: MAIN,
      name: text(name),
      headers: off(bit(flags, 0)),
      rowNumbers: on(bit(flags, 1)),
      disableRefresh: on(bit(flags, 2)),
      backgroundRefresh: off(bit(flags, 3)),
      firstBackgroundRefresh: on(bit(flags, 4) && bit(flags, 3)),
      refreshOnLoad: on(bit(flags, 5)),
      growShrinkType,
      fillFormulas: on(bit(flags, 7)),
      removeDataOnSave: on(!bit(flags, 9)),
      disableEdit: on(bit(flags, 10)),
      preserveFormatting: off(bit(layout, 0)),
      adjustColumnWidth: off(bit(layout, 1)),
      connectionId,
      autoFormatId: format,
      applyNumberFormats: bit(formats, 0),
      applyBorderFormats: bit(formats, 3),
      applyFontFormats: bit(formats, 1),
      applyPatternFormats: bit(formats, 4),
      applyAlignmentFormats: bit(formats, 2),
      applyWidthHeightFormats: bit(formats, 5),
    }, refresh);
  }

  // How the last answer was, as {xml(columns), lost}
  refreshOf({flags: options, refresh, fields = []}, sort) {
    const nothing = {xml: () => undefined, lost: sort ? 1 : 0};
    if (!refresh || !fields.length) return nothing;
    const [range, flags, custom, nextId, left, right, , deleted] = refresh;
    const [top, bottom, first, last] = range;
    const hasTitles = bit(options, 0) === 1;
    let lost = 0;
    let state;
    if (sort) {
      // one that is not known is counted with those of the sheet
      state = sortOf(sort, undefined, hasTitles && sort[2][0] === top && top < bottom);
    } else if (bit(flags, 20)) {
      // Excel 2003 and before say it in the columns
      const width = last - first + 1;
      const from = width === fields.length ? first : first + left;
      const isKnown = width === fields.length || width === fields.length + left + right;
      const start = hasTitles && top < bottom ? top + 1 : top;
      const conditions = fields
        .map(([field], i) => [(field >> 3) & 255, [bit(field, 2), [start, bottom, from + i, from + i], -1, 0, '']])
        .filter(([key]) => key)
        .sort(([a], [b]) => a - b)
        .map(([, condition]) => condition);
      if (isKnown && !custom && conditions.length) {
        state = sortOf([bit(flags, 21) << 1, 0, [start, bottom, first, last], ...conditions], undefined, false);
      }
      if (!state) lost++;
    }
    const xml = columns => element(
      'queryTableRefresh',
      {
        preserveSortFilterLayout: off(bit(flags, 0)),
        fieldIdWrapped: on(bit(flags, 23)),
        headersInLastRefresh: off(bit(flags, 25)),
        minimumVersion: VERSIONS[(flags >> 26) & 31],
        nextId,
        unboundColumnsLeft: orNothing(left),
        unboundColumnsRight: orNothing(right),
      },
      element('queryTableFields', {count: fields.length}, fields.map(([field, id, name]) =>
        element('queryTableField', {
          id,
          name: text(name),
          // a number of a row is not one of the user
          dataBound: off(!bit(field, 0) || bit(field, 11)),
          rowNumbers: on(bit(field, 11)),
          fillFormulas: on(bit(field, 1)),
          clipped: on(bit(field, 16) && !bit(field, 0)),
          tableColumnId: columns && columns.get(id),
        }))),
      deleted.length && element('queryTableDeletedFields', {count: deleted.length}, deleted.map(name =>
        element('deletedField', {name: text(name)}))),
      state
    );
    return {xml, lost};
  }

  // The connections as a part of the workbook, or undefined if there are none
  finish() {
    this.known.filter(known => !this.used.has(known)).forEach(known => {
      const {kind, target, flags, texts, ole, name} = known;
      // the pivot table is not here, and it has a warning
      if (target === 1 || Array.isArray(target)) return;
      // the rest of it was in a query that is damaged
      if (target !== 0 && [DATABASE, OLE_DB].includes(kind) && !texts[1] && !ole.length) {
        this.gone++;
        return;
      }
      this.connect(known, known, {
        name: name || 'Connection',
        background: bit(flags, 6),
        onLoad: bit(flags, 7),
        saveData: bit(flags, 8),
        savePassword: bit(flags, 0),
        onlyTables: bit(flags, 1),
      });
    });
    if (!this.list.length) return undefined;
    const part = partOf('xl/connections.xml', 'connections', element('connections', {xmlns: MAIN}, this.list));
    return {Id: 'rIdConnections', Type: RelType.Connections, part};
  }
}

module.exports = {Queries, nameOf};
