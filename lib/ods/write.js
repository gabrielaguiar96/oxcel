// Makes the .ods of a workbook. All that is in the workbook is taken at once, as for an .xlsx, so it can change while the
// file is packed
const {element, attributesOf, xmlEncode, NAMESPACES} = require('./xml');
const {CellStyles, fontAttributes} = require('./write-styles');
const {SheetWriter, addressOf} = require('./write-body');
const {settingsXml} = require('./write-page');
const {colorsOf} = require('./colors');
const {toOpen, openSheet, UnknownFormula} = require('./formulas');
const {refOf} = require('../xlsx/xform/sheet/auto-filter-xform');
const {parseArea} = require('../doc/data-validations');
const {Warnings, addAll} = require('../xlsx/keep/warnings');
const lazy = require('../utils/lazy')({
  fs: () => require('fs'),
  SpliceTables: () => require('../doc/splice-tables'),
});

const VERSION = '1.3';
const MIME = 'application/vnd.oasis.opendocument.spreadsheet';
const HEAD = '<?xml version="1.0" encoding="UTF-8"?>\n';
const DEFAULT_FONT = {name: 'Calibri', size: 11};
const PICTURES = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  svg: 'image/svg+xml',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  webp: 'image/webp',
};
// how much of a text becomes bytes at once
const PIECE = 4 * 1024 * 1024;

const openDocument = (name, prefixes) => {
  const attributes = {};
  prefixes.forEach(prefix => {
    attributes[`xmlns:${prefix}`] = NAMESPACES[prefix];
  });
  attributes['office:version'] = VERSION;
  return `${HEAD}<${name}${attributesOf(attributes)}>`;
};

// One text for all of a big sheet can be longer than a text may be
const toBytes = pieces => {
  const chunks = [];
  let text = '';
  pieces.flat(Infinity).forEach(piece => {
    if (!piece) return;
    text += piece;
    if (text.length > PIECE) {
      chunks.push(Buffer.from(text));
      text = '';
    }
  });
  chunks.push(Buffer.from(text));
  return Buffer.concat(chunks);
};

// The pictures of the workbook that a sheet shows
class Pictures {
  constructor(media, warn) {
    this.media = media || [];
    this.warn = warn;
    this.used = new Map();
  }

  pathOf(id) {
    const medium = this.media[id];
    if (!medium || (medium.type && medium.type !== 'image')) return undefined;
    if (!this.used.has(medium)) {
      const extension = `${medium.extension || 'png'}`.toLowerCase();
      if (!PICTURES[extension]) this.warn('images');
      const path = PICTURES[extension] && `Pictures/image${this.used.size + 1}.${extension}`;
      this.used.set(medium, {path, type: PICTURES[extension]});
    }
    return this.used.get(medium).path;
  }

  // [{path, type, data, options}], with what the pictures are now
  files() {
    return [...this.used]
      .filter(([, {path}]) => path)
      .map(([medium, {path, type}]) => {
        const {buffer, base64, filename} = medium;
        if (buffer) return {path, type, data: buffer};
        if (base64)
          return {path, type, data: base64.slice(base64.indexOf(',') + 1), options: {base64: true}};
        if (!filename) throw new Error('Unsupported media');
        return {path, type, data: lazy.fs.promises.readFile(filename)};
      });
  }
}

// The places of the tables, for the formulas: name in small letters => {sheet, top, left, ...}
const tablesOf = worksheets => {
  const tables = new Map();
  worksheets.forEach(worksheet => {
    worksheet.getTables().forEach(item => {
      const model = item.model || (item.table && item.table.model) || item;
      const {name, displayName, tableRef, headerRow, totalsRow, columns} = model;
      const area = tableRef && parseArea(tableRef);
      if (!area) return;
      const table = {
        ...area,
        sheet: worksheet.name,
        hasHeader: headerRow !== false,
        hasTotals: !!totalsRow,
        columns: columns.map(column => column.name),
        name: displayName || name,
      };
      [name, displayName].forEach(own => own && tables.set(own.toLowerCase(), table));
    });
  });
  return tables;
};

// {book, local: worksheet => [xml]} with the names
const namesOf = (workbook, worksheets, tableOf, warn) => {
  const local = new Map();
  const book = [];
  workbook.definedNames
    .getModel(worksheets)
    .forEach(({name, ranges, formula, localSheetId, attributes}) => {
      if (/^_xlnm\./i.test(name)) return;
      const sheet = worksheets[localSheetId];
      const [first] = worksheets;
      const base = `$${openSheet((sheet || first).name)}.$A$1`;
      const isHidden = attributes && /^(?:1|true)$/.test(attributes.hidden);
      const own = {
        'table:name': name,
        'table:base-cell-address': base,
        'loext:hidden': isHidden ? 'true' : undefined,
      };
      let xml;
      try {
        const text = ranges && ranges.length ? ranges.join(',') : formula;
        const made = toOpen(`${text}`.replace(/^\s*=/, ''), {tableOf}).slice(4);
        const [, range] = /^\[([^[\]]*)\]$/.exec(made) || [];
        const isPlace = range && !range.includes('#REF!') && ranges && ranges.length;
        xml = isPlace
          ? element('table:named-range', {...own, 'table:cell-range-address': range})
          : element('table:named-expression', {...own, 'table:expression': made});
      } catch (error) {
        if (!(error instanceof UnknownFormula)) throw error;
        warn('names');
        return;
      }
      if (!sheet) book.push(xml);
      else local.set(sheet, [...(local.get(sheet) || []), xml]);
    });
  return {book, local};
};

const databasesOf = (worksheets, tables) => {
  const list = [...new Set(tables.values())].map(({name, sheet, hasHeader, hasTotals, ...area}) =>
    element('table:database-range', {
      'table:name': name,
      'table:target-range-address': addressOf(sheet, area, true),
      'table:contains-header': hasHeader ? undefined : 'false',
      'calcext:contains-footer': hasTotals ? 'true' : undefined,
      'table:display-filter-buttons': hasHeader ? 'true' : undefined,
    })
  );
  worksheets.forEach(worksheet => {
    const ref = refOf(worksheet.autoFilter);
    const area = ref && parseArea(ref);
    if (!area) return;
    // Without a name: Excel makes a table of a range with one, even with that LibreOffice gives,
    // and then takes the file for a damaged one if there are merged cells in it
    list.push(
      element('table:database-range', {
        'table:target-range-address': addressOf(worksheet.name, area, true),
        'table:display-filter-buttons': 'true',
      })
    );
  });
  return element('table:database-ranges', undefined, list);
};

const metaXml = workbook => {
  const text = (name, value, attributes) =>
    value !== undefined &&
    value !== null &&
    value !== '' &&
    element(name, attributes, xmlEncode(`${value}`));
  const date = (name, value) =>
    value &&
    !Number.isNaN(new Date(value).getTime()) &&
    text(name, new Date(value).toISOString().replace(/\.000Z$/, 'Z'));
  const own = (name, value) => text('meta:user-defined', value, {'meta:name': name});
  return element('office:meta', undefined, [
    text('meta:initial-creator', workbook.creator),
    text('dc:creator', workbook.lastModifiedBy || workbook.creator),
    date('meta:creation-date', workbook.created || new Date()),
    date('dc:date', workbook.modified || new Date()),
    date('meta:print-date', workbook.lastPrinted),
    text('dc:title', workbook.title),
    text('dc:subject', workbook.subject),
    text('dc:description', workbook.description),
    text('dc:language', workbook.language),
    `${workbook.keywords || ''}`
      .split(/[,;]/)
      .map(word => word.trim())
      .filter(Boolean)
      .map(word => text('meta:keyword', word)),
    own('Company', workbook.company),
    own('Manager', workbook.manager),
    own('Category', workbook.category),
  ]);
};

// What the workbook has and an .ods of oxcel does not
const warnOfOthers = (workbook, worksheets, warn) => {
  const {_preserved: kept, _chartsheets: chartsheets} = workbook;
  if (kept) {
    if (kept.macros) warn('macros');
    if (kept.externalLinks && Object.keys(kept.externalLinks).length) warn('externalLinks');
  }
  if ((chartsheets && chartsheets.length) || (kept && (kept.chartsheets || []).length))
    warn('sheets');
  if (workbook._protection) warn('workbookProtection');
  worksheets.forEach(worksheet => {
    const {_charts: charts, pivotTables, _preserved: own} = worksheet;
    if (charts && charts.length) warn('charts', worksheet);
    if (pivotTables && pivotTables.length) warn('pivotTables', worksheet);
    if (worksheet.getTables().length) warn('tables', worksheet);
    if (!own) return;
    if (own.drawing && (own.drawing.anchors || []).length) warn('shapes', worksheet);
    if (own.rels && Object.keys(own.rels).length) warn('parts', worksheet);
  });
};

// {name: text or bytes} in the order of the file
const partsOf = workbook => {
  const {worksheets} = workbook;
  if (!worksheets.length) throw new Error('An .ods needs at least one sheet');
  const warnings = new Warnings();
  const warn = (kind, worksheet) => {
    warnings.add(`${kind}.toOds`, worksheet ? worksheet.name : undefined);
  };
  const colorOf = colorsOf(workbook._themes);
  const defaultFont = {...DEFAULT_FONT, ...workbook.defaultFont};
  const newStyles = () => new CellStyles({defaultFont, colorOf, warn});
  const [styles, headerStyles] = [newStyles(), newStyles()];
  const tables = tablesOf(worksheets);
  const tableOf = name => (name ? tables.get(name.toLowerCase()) : undefined);
  const names = namesOf(workbook, worksheets, tableOf, warn);
  const pictures = new Pictures(workbook.media, warn);
  const date1904 = !!(workbook.properties && workbook.properties.date1904);
  const book = {
    styles,
    headerStyles,
    colorOf,
    warn,
    tables,
    date1904,
    defaultFont,
    pictures,
    localNames: names.local,
    pages: [],
    validations: [],
    validationNames: new Set(),
  };
  const body = worksheets.map(worksheet => new SheetWriter(worksheet, book).write());
  warnOfOthers(workbook, worksheets, warn);

  const content = toBytes([
    openDocument(
      'office:document-content',
      Object.keys(NAMESPACES).filter(name => !/^(?:manifest|config|meta)$/.test(name))
    ),
    '<office:scripts/>',
    styles.faces(),
    '<office:automatic-styles>',
    styles.numberXml,
    styles.automatic,
    '</office:automatic-styles><office:body><office:spreadsheet>',
    element(
      'table:calculation-settings',
      {
        'table:case-sensitive': 'false',
        'table:automatic-find-labels': 'false',
        'table:use-regular-expressions': 'false',
        'table:use-wildcards': 'true',
      },
      date1904 && element('table:null-date', {'table:date-value': '1904-01-01'})
    ),
    book.validations.length && element('table:content-validations', undefined, book.validations),
    body,
    element('table:named-expressions', undefined, names.book),
    databasesOf(worksheets, tables),
    '</office:spreadsheet></office:body></office:document-content>',
  ]);

  // the formats that the styles of the rules need are in the other part
  const needed = new Set(styles.ruleXml.map(({number}) => number).filter(Boolean));
  const numbers = [...styles.numbers.values()]
    .filter(({name}) => name)
    .map(({name}, i) => needed.has(name) && styles.numberXml[i]);
  const text = fontAttributes(defaultFont, colorOf);
  headerStyles.fonts.forEach(name => styles.fonts.add(name));
  const stylesXml = [
    openDocument(
      'office:document-styles',
      Object.keys(NAMESPACES).filter(name => !/^(?:manifest|config|meta|form)$/.test(name))
    ),
    styles.faces(),
    '<office:styles>',
    element(
      'style:default-style',
      {'style:family': 'table-cell'},
      element('style:text-properties', text)
    ),
    numbers,
    element('style:style', {'style:name': 'Default', 'style:family': 'table-cell'}),
    styles.ruleXml.map(({xml}) => xml),
    '</office:styles><office:automatic-styles>',
    book.pages.map(({layout}) => layout),
    headerStyles.automatic,
    '</office:automatic-styles><office:master-styles>',
    book.pages.map(({master}) => master),
    '</office:master-styles></office:document-styles>',
  ];
  const settings = [
    openDocument('office:document-settings', ['office', 'config', 'xlink']),
    element('office:settings', undefined, settingsXml(workbook, worksheets)),
    '</office:document-settings>',
  ];
  const meta = [
    openDocument('office:document-meta', ['office', 'meta', 'dc', 'xlink']),
    metaXml(workbook),
    '</office:document-meta>',
  ];
  return {
    warnings,
    pictures: pictures.files(),
    parts: {
      'content.xml': content,
      'styles.xml': toBytes(stylesXml),
      'settings.xml': toBytes(settings),
      'meta.xml': toBytes(meta),
    },
  };
};

const manifestXml = (parts, pictures) => {
  const entry = (path, type, version) =>
    element('manifest:file-entry', {
      'manifest:full-path': path,
      'manifest:version': version,
      'manifest:media-type': type,
    });
  return [
    `${HEAD}<manifest:manifest xmlns:manifest="${NAMESPACES.manifest}" manifest:version="${VERSION}">`,
    entry('/', MIME, VERSION),
    ...Object.keys(parts).map(name => entry(name, 'text/xml')),
    ...pictures.map(({path, type}) => entry(path, type)),
    '</manifest:manifest>',
  ].join('');
};

// Puts the parts of the workbook in `zip`, a ZipWriter
const addParts = (workbook, zip) => {
  const undos = [];
  let made;
  try {
    workbook.worksheets.forEach(worksheet => {
      if (worksheet.getTables().length) lazy.SpliceTables.settleTables(worksheet, undos);
    });
    made = partsOf(workbook);
  } finally {
    undos.reverse().forEach(undo => undo());
  }
  const {parts, pictures, warnings} = made;
  // what the file is, where any program sees it
  zip.append(MIME, {name: 'mimetype', isStored: true});
  Object.keys(parts).forEach(name => zip.append(parts[name], {name}));
  pictures.forEach(({path, data, options}) => zip.append(data, {name: path, ...options}));
  zip.append(manifestXml(parts, pictures), {name: 'META-INF/manifest.xml'});
  addAll(workbook.warnings, warnings.list);
  return zip;
};

module.exports = {addParts};
