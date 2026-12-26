// From what the Rust engine reads in an .xls to the model of a workbook
/* eslint-disable no-bitwise, max-classes-per-file */
const crypto = require('crypto');
const Range = require('../doc/range');
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const Enums = require('../doc/enums');
const {LazyRows} = require('../xlsx/fast-read');
const {NUMBER, SHARED, RESULT, FORMULA} = require('../engine/types');
const DxfXform = require('../xlsx/xform/style/dxf-xform');
const RelType = require('../xlsx/rel-type');
const {originOf} = require('../xlsx/keep/styles');
const Styles = require('./styles');
const {Drawing, noteOf} = require('./drawing');
const ChartDrawing = require('./chart-drawing');
const {Charts} = require('./chart');
const {element} = require('./xml');
const {Grid, usualWidth} = require('./grid');
const {validationsOf, conditionsOf} = require('./rules');
const {phoneticsOf, phoneticOf} = require('./phonetics');
const attachedOf = require('./attached');
const lookOf = require('./look');
const {workbookViews, sheetViews} = require('./views');
const {sheetElements, workbookElements, userPropertiesOf, passwordOf} = require('./elements');

const {ValueType} = Enums;

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const VBA_TYPE = 'application/vnd.ms-office.vbaProject';
const STATES = ['visible', 'hidden', 'veryHidden'];
const PANES = ['bottomRight', 'topRight', 'bottomLeft', 'topLeft'];

// The texts of the cells. Some have more than one font
class Strings {
  constructor(strings, runs, styles) {
    this.strings = strings;
    this.styles = styles;
    this.runs = runs;
    this.rich = new Map();
    for (let i = 0; i < runs.length; i += (runs[i + 1] + 1) * 2) this.rich.set(runs[i], i + 1);
    this.cache = new Map();
  }

  get length() {
    return this.strings.length;
  }

  getString(index) {
    let value = this.cache.get(index);
    if (value === undefined) {
      value = this.strings.get(index);
      if (this.rich.has(index)) value = this.richText(value, this.rich.get(index));
      this.cache.set(index, value);
    }
    return value;
  }

  richText(text, at) {
    const runs = this.runs.subarray(at + 1).subarray(0, this.runs[at] * 2);
    const parts = [];
    let from = 0;
    let font;
    for (let i = 0; i <= runs.length; i += 2) {
      const isLast = i === runs.length;
      const to = isLast ? text.length : runs[i];
      if (to > from) parts.push(font ? {font, text: text.slice(from, to)} : {text: text.slice(from, to)});
      from = Math.max(from, to);
      if (!isLast) font = this.styles.font(runs[i + 1]);
    }
    // a text with one font from its first character on is still a rich text: the font of the cell
    // is another one
    return parts.length ? {richText: parts} : text;
  }
}

// The rows, but a date is what lib/xls/formats.js says, and only a number can be one. ExcelJS makes
// a date of a formula that gives '', and that is a wrong date
class Rows extends LazyRows {
  constructor(sheet, rows, options) {
    super({...sheet, attributes: []}, options);
    this.xlsStyles = options.styles;
    this.emptyText = '';
    for (let i = 0; i < rows.length; i += 4) {
      const [at, height, flags, style] = rows.subarray(i, i + 4);
      const entry = style && options.styles.get(style);
      this.attributes.set(at, {
        height: height ? height / 20 : NaN,
        hidden: !!(flags & 32),
        outlineLevel: flags & 7,
        style: entry && this.rowStyleOf(entry.style),
      });
    }
  }

  styleOf(id) {
    let entry = this.styleCache[id];
    if (!entry) {
      const {style, isDate = false} = (id && this.styles.get(id)) || {};
      entry = this.styleCache[id] = {style, isDate, snapshot: style};
    }
    return entry;
  }

  // what CellXform.reconcile does for the cells of an .xlsx
  reconciled(i, address, formula) {
    const model = this.modelOf(i, address, formula);
    const {style, isDate} = this.styleOf(model.styleId || 0);
    const type = this.sheet.types[i];
    model.styleId = undefined;
    if (style) model.style = style;

    const field = type & FORMULA ? 'result' : 'value';
    if (isDate && (type & ~FORMULA) === NUMBER) {
      model[field] = utils.excelToDate(model[field], this.options.date1904);
      if (!(type & FORMULA)) model.type = ValueType.Date;
    }
    if (type === SHARED) {
      model.value = this.options.sharedStrings.getString(model.value);
      if (model.value.richText) model.type = ValueType.RichText;
    }
    const hyperlink = this.options.hyperlinkMap[address];
    if (hyperlink) {
      model.text = model.value;
      model.value = undefined;
      model.type = ValueType.Hyperlink;
      [model.hyperlink, model.tooltip] = hyperlink;
    }
    return model;
  }
}

const isOn = list => !!(list && list[0]);

// the place of a cell that starts with 0
const addressOf = (row, col) => colCache.encodeAddress(row + 1, Math.min(col, 16383) + 1);

const viewOf = meta => {
  const [flags = 0xb6, topRow = 0, leftCol = 0, , , breakZoom, normalZoom] = meta.view || [];
  const has = bit => (flags & (1 << bit)) !== 0;
  const isBreakView = has(11);
  const zoom = meta.zoom && meta.zoom[1] ? Math.round((meta.zoom[0] * 100) / meta.zoom[1]) : 100;
  const view = {
    workbookViewId: 0,
    rightToLeft: has(6),
    state: 'normal',
    showRuler: true,
    showRowColHeaders: has(2),
    showGridLines: has(1),
    zoomScale: zoom || 100,
    zoomScaleNormal: (isBreakView ? normalZoom : zoom) || 100,
  };
  if (isBreakView) {
    view.style = 'pageBreakPreview';
    view.zoomScale = zoom === 100 && breakZoom ? breakZoom : view.zoomScale;
  }
  const [pageZoom, layout] = meta.pageLayout || [];
  if (layout & 1 && !isBreakView) {
    view.style = 'pageLayout';
    view.showRuler = !!(layout & 2);
    view.zoomScale = pageZoom || view.zoomScale;
  }
  let active = 3;
  const [x, y, paneRow = topRow, paneCol = leftCol, pane] = meta.pane || [];
  if (x || y) {
    active = pane === undefined ? 0 : pane & 3;
    view.state = has(3) ? 'frozen' : 'split';
    view.xSplit = x;
    view.ySplit = y;
    // the rows and columns that are frozen may start later than A1
    view.topLeftCell = addressOf(y ? paneRow : topRow, x ? paneCol : leftCol);
    if (view.state === 'split') view.activePane = PANES[active];
  }
  const selection = meta.selections.find(([where]) => where === active);
  if (selection) view.activeCell = addressOf(selection[1], selection[2]);
  return view;
};

const pageSetupOf = meta => {
  const setup = {fitToPage: !!(meta.options && meta.options[0] & 0x100)};
  const [paper, scale, first, width, height, flags, dpi, dpiY, header, footer] = meta.paper || [];
  const [left, right, top, bottom] = meta.margins;
  const or = (value, other) => (value === null || value === undefined ? other : value);
  setup.margins = {
    left: or(left, 0.75),
    right: or(right, 0.75),
    top: or(top, 1),
    bottom: or(bottom, 1),
    header: or(header, 0.5),
    footer: or(footer, 0.5),
  };
  if (meta.paper) {
    const has = bit => (flags & (1 << bit)) !== 0;
    // without the data of a printer, the size and the direction of the paper mean nothing
    const isKnown = !has(2);
    Object.assign(setup, {
      paperSize: (isKnown && paper) || undefined,
      orientation: isKnown && !has(6) && !has(1) ? 'landscape' : 'portrait',
      horizontalDpi: (isKnown && dpi) || 4294967295,
      verticalDpi: (isKnown && dpiY) || 4294967295,
      pageOrder: has(0) ? 'overThenDown' : 'downThenOver',
      blackAndWhite: has(3),
      draft: has(4),
      cellComments: 'None',
      errors: 'displayed',
      scale: (isKnown && scale) || 100,
      fitToWidth: width,
      fitToHeight: height,
      firstPageNumber: has(7) ? first : 1,
      useFirstPageNumber: has(7),
    });
  }
  setup.showRowColHeaders = isOn(meta.headings);
  setup.showGridLines = isOn(meta.gridLines);
  setup.horizontalCentered = isOn(meta.centerX);
  setup.verticalCentered = isOn(meta.centerY);
  return setup;
};

const headerFooterOf = ({header, footer, pages, pageTexts = []}) => {
  if (!header && !footer && !pages) return undefined;
  const [flags = 0] = pages || [];
  const [evenHeader, evenFooter, firstHeader, firstFooter] = pageTexts;
  const model = {
    differentFirst: !!(flags & 2),
    differentOddEven: !!(flags & 1),
    oddHeader: header,
    oddFooter: footer,
    evenHeader,
    evenFooter,
    firstHeader,
    firstFooter,
  };
  Object.keys(model).forEach(name => model[name] || delete model[name]);
  return Object.keys(model).length ? model : undefined;
};

const ALLOWED = ['formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'selectLockedCells', 'sort', 'autoFilter', 'pivotTables', 'selectUnlockedCells'];

const protectionOf = ({protect, protectObjects, protectScenarios, password, allow = []}) => {
  if (!isOn(protect)) return null;
  const protection = {sheet: true};
  // the short hash of it
  if (isOn(password)) protection.password = passwordOf(password[0]);
  if (isOn(protectObjects)) protection.objects = false;
  if (isOn(protectScenarios)) protection.scenarios = false;
  ALLOWED.forEach((name, i) => {
    const isAllowed = allow.length ? (allow[0] & (4 << i)) !== 0 : name.startsWith('select');
    if (name.startsWith('select')) {
      if (!isAllowed) protection[name] = false;
    } else if (isAllowed) protection[name] = true;
  });
  return protection;
};

const propertiesOf = (meta, styles) => {
  const properties = {
    // the first bit is for a height of its own
    defaultRowHeight: (meta.defaultHeight && meta.defaultHeight[1] / 20) || 12.75,
    dyDescent: 0,
    outlineLevelRow: 0,
    outlineLevelCol: 0,
  };
  if (isOn(meta.standardWidth)) [properties.defaultColWidth] = meta.standardWidth.map(width => width / 256);
  // in characters of 7 pixels, with 5 pixels around them, and Excel takes a number that 8 divides
  else if (isOn(meta.defaultWidth)) {
    properties.defaultColWidth = Math.floor((usualWidth(meta.defaultWidth[0]) * 256) / 7) / 256;
  }
  const color = meta.tabColor ? styles.fullColor(...meta.tabColor) : isOn(meta.tab) && styles.color(meta.tab[0]);
  if (color) properties.tabColor = color;
  if (meta.options && (meta.options[0] & 0xc0) !== 0xc0) {
    properties.outlineProperties = {summaryBelow: !!(meta.options[0] & 0x40), summaryRight: !!(meta.options[0] & 0x80)};
  }
  return properties;
};

const columnsOf = ({cols}, styles) => {
  const columns = [];
  let next = 0;
  cols
    .sort((a, b) => a[0] - b[0])
    .forEach(([first, last, width, style, flags]) => {
      const min = Math.max(first, next);
      const max = Math.min(last, 255);
      if (max < min) return;
      next = max + 1;
      const column = {min: min + 1, max: max + 1, width: width / 256};
      const entry = styles.get(style + 1);
      if (entry) column.style = entry.style;
      if (flags & 1) column.hidden = true;
      if ((flags >> 8) & 7) column.outlineLevel = (flags >> 8) & 7;
      if (flags & 0x1000) column.collapsed = true;
      columns.push(column);
    });
  return columns;
};

// Sheet!$A$1 or Sheet!$A$1:$B$2, as many as there are, but not #REF!$A$1
const RANGES = /^(?:'(?:[^']|'')+'|[^'!,#][^'!,]*)!\$[A-Z]+\$\d+(?::\$[A-Z]+\$\d+)?(?:,|$)/;

const rangesOf = text => {
  const ranges = [];
  // a list may have parentheses around it
  if (/^\(.*\)$/.test(text)) text = text.slice(1, -1);
  while (text) {
    const [range] = RANGES.exec(text) || [];
    if (!range) return null;
    ranges.push(range.replace(/,$/, ''));
    text = text.slice(range.length);
  }
  return ranges.length ? ranges : null;
};

// without the name of the sheet
const plainRange = text => {
  const {tl, br} = new Range(text);
  return `${tl}:${br}`;
};

const MESSAGES = {
  chartParts: 'Some charts are read without a part of them: a theme of their own, the place of a label that the user moved, a formula that is not known, or a look of Excel 2007',
  chartLooks: 'Some charts are close to the file, and not the same: a label of a pie that the user moved, or a gradient that an .xlsx does not have',
  charts: 'Some charts are not read, because they have nothing to show or are damaged',
  chartSheets: 'Some sheets that are only a chart are not read, because they have nothing to show or are damaged',
  macroSheets: 'Sheets with macros or dialogs of Excel 4.0 or 5.0 are not read',
  sharedWorkbook: 'The history of changes and the users of a shared workbook are not read',
  template: 'The file is a template. The one that you save is not',
  phonetics: 'Some texts are read without how to say them in Japanese, because that is damaged',
  printerSettings: 'What a printer of a Mac or of an old Windows says is not read. The paper, the margins and the scale are there',
  attachedXml: 'Some of the XML that a program put in the file is not read, because it is damaged',
  webOptions: 'How to publish the file as a web page is not read',
  macros: 'The macros are not read, because they are of Excel 5.0 or 95, or damaged',
  comments: 'Some comments are not read, because the box with their text is not there',
  images: 'Some images are not read, because their kind is not known, they are damaged, or a program wrote them as Excel 5.0 and 95 do',
  shapes: 'Some shapes are not read: WordArt without words, those that have no place, and those that are damaged',
  shapeLocks: 'Some shapes in a chart were not locked or not printed, and now they are as the others, because an .xlsx cannot say it',
  shapeParts: 'Some shapes are read without a part of them: a look in three dimensions, WordArt that is in a mirror or in a form that an .xlsx does not have, a shadow or a pattern that an .xlsx does not have, the exact room between the letters of WordArt, what Excel 2007 says about them and is damaged or not known, or a macro, a cell or another shape that they use and that is not known',
  formControls: 'Some form controls are not read: those of Excel 5.0 and 95, those in a chart, and the frame of a dialog',
  controlParts: 'Some form controls, like buttons and lists, are read without a part of them: a cell, a list or a macro that they use and that is not known, or the group that they were in',
  embeddedObjects: 'Documents of other programs and ActiveX controls in a sheet are not read. Their pictures are there',
  dataValidations: 'Some data validations are not read, because their formulas are not known',
  conditionalFormattings: 'Some conditional formats are not read, because the file has only a part of them, or they are of a kind or have a formula that is not known',
  pivotTables: 'Pivot tables are not read. Their cells are there as values',
  tables: 'Tables are not read. Their cells are there',
  scenarios: 'Some scenarios are not read, because they are damaged',
  dataTables: 'What-if data tables are not read. Their cells have the last result',
  filterCriteria: 'Some criteria of an autofilter are not read, because they are damaged. The range of the filter is there, and the same rows are hidden',
  headerImages: 'Images in the header or footer are not read',
  customViews: 'Some of the views that a user made are read without a part of them, or not at all, because they are damaged or have a picture in the header',
  externalLinks: 'Links to other workbooks are not read',
  externalFormulas: 'Formulas that use another workbook are not read. Their cells have the last result',
  consolidation: 'The ranges that a sheet consolidates are not read. Their results are there',
  queryTables: 'Queries to other data are not read. Their cells have the last result',
  smartTags: 'Smart tags are not read',
  features: 'Some ranges with a password or with errors to ignore are not read, because they are damaged',
  permissions: 'Ranges that some users change without a password are read without the list of those users',
  sorts: 'How some ranges were sorted is not read, because the file only has the names of the columns, a color is not there, or it was by the strokes or the sound of Chinese letters. The rows are in that order',
  theme: 'The theme is not read, because it has pictures or is damaged. The colors that use it may look different',
  formulas: 'Some formulas are not known. Their cells have the last result',
  definedNames: 'Names of macros, names that use another workbook, and names with formulas that are not known are not read',
  hyperlinks: 'Some hyperlinks are not read: the cell is empty or has a formula, or the link is not known',
  mergedCells: 'Some merged cells are not read, because they overlap others or are not valid',
};

// one for each kind: the engine and the rest of this file may both have found some
const warningsOf = (notRead, worksheet) => {
  const counts = new Map();
  notRead.forEach(([feature, count]) => counts.set(feature, (counts.get(feature) || 0) + count));
  return Array.from(counts, ([feature, count]) => ({
    feature,
    ...(worksheet && {worksheet}),
    count,
    message: MESSAGES[feature],
  }));
};

// The names go to the workbook, and those with a meaning for Excel to the sheets
const readNames = (names, worksheets, byIndex, hasMacros) => {
  const definedNames = [];
  const known = new Set();
  let lost = 0;
  names.forEach(([name, sheet, isBuiltIn, isHidden, text, comment]) => {
    // a function of VBA
    if (text === 0 && hasMacros) return;
    // LibreOffice writes them so if they are not $A$1:$F$20 but $A1:$F20, which is what ExcelJS puts
    // in an .xlsx
    if (name.startsWith('_xlnm.')) {
      name = name.slice(6);
      isBuiltIn = true;
      text = text && text.replace(/(\$[A-Z]+)(\d+)(?=:|,|$)/g, '$1$$$2');
    }
    const ranges = text ? rangesOf(text) : null;
    const worksheet = byIndex.get(sheet - 1);
    if (isBuiltIn) {
      // the range of a filter has a name that oxcel does not need, and some programs have it twice
      if (name === '_FilterDatabase') {
        if (worksheet && ranges && worksheet.hasFilter) worksheet.autoFilter = plainRange(ranges[0]);
        return;
      }
      if (name === 'Print_Area' && worksheet && ranges) {
        worksheet.pageSetup.printArea = ranges.map(plainRange).join('&&');
        return;
      }
      if (name === 'Print_Titles' && worksheet && text) {
        const [, rows] = /!(\$\d+:\$\d+)/.exec(text) || [];
        const [, columns] = /!(\$[A-Z]+:\$[A-Z]+)/.exec(text) || [];
        if (rows) worksheet.pageSetup.printTitlesRow = rows.replace(/\$/g, '');
        if (columns) worksheet.pageSetup.printTitlesColumn = columns.replace(/\$/g, '');
        if (rows || columns) return;
      }
      name = `_xlnm.${name}`;
    }
    const key = `${sheet} ${name.toLowerCase()}`;
    if (!text || known.has(key) || (sheet && !worksheet)) {
      // a function that is newer than the format has a hidden name
      if (!(isHidden && /^_xlfn/i.test(name))) lost++;
      return;
    }
    known.add(key);
    // see lib/doc/defined-names.js
    const definedName = {name, ranges: ranges || []};
    if (!ranges) definedName.formula = text;
    if (sheet) definedName.localSheetId = worksheets.indexOf(worksheet);
    if (isHidden) definedName.attributes = {hidden: '1'};
    if (comment) definedName.attributes = {...definedName.attributes, comment};
    definedNames.push(definedName);
  });
  return {definedNames, lost};
};

// Worksheet.mergeCellsWithoutStyle looks for others that overlap, and that is slow if there are many.
// The engine has done it
const mergeCells = (worksheet, merges) => {
  for (let i = 0; i < merges.length; i += 4) {
    const [top, left, bottom, right] = merges.subarray(i, i + 4);
    const master = worksheet.getCell(top, left);
    for (let row = top; row <= bottom; row++) {
      for (let col = left; col <= right; col++) {
        if (row > top || col > left) worksheet.getCell(row, col).merge(master, true);
      }
    }
    worksheet._merges[master.address] = new Range(top, left, bottom, right);
  }
};

const DATES = ['created', 'modified', 'lastPrinted'];

// The pictures of a file that a sheet uses. `idOf` takes a number from 1
const mediaOf = files => {
  const media = [];
  const ids = new Map();
  const add = ({extension, data}) => media.push({type: 'image', name: `image${media.length + 1}`, extension, buffer: data}) - 1;
  const idOf = number => {
    const file = files[number - 1];
    if (!file || !file.extension) return undefined;
    if (!ids.has(number)) ids.set(number, add(file));
    return ids.get(number);
  };
  // a picture that is also in a shape of Excel 2007 may be one of these
  let byHash;
  const hashOf = data => crypto.createHash('sha1').update(data).digest('hex');
  const idOfFile = file => {
    if (!byHash) {
      byHash = new Map();
      files.forEach(({extension, data}, i) => {
        if (extension) byHash.set(hashOf(data), () => idOf(i + 1));
      });
    }
    const hash = hashOf(file.data);
    if (!byHash.has(hash)) {
      const id = add(file);
      byHash.set(hash, () => id);
    }
    return byHash.get(hash)();
  };
  return {media, add, idOf, idOfFile};
};

// Whether the first cell of a range has a text. A chart needs to know it
const textFinder = sheets => {
  const byName = new Map(sheets.map(({meta, cells}) => [meta.name.toLowerCase(), cells]));
  return formula => {
    const [, quoted, plain, col, row] = /^(?:'((?:[^']|'')+)'|([^'!]+))!\$([A-Z]{1,3})\$(\d+)/.exec(formula) || [];
    const cells = byName.get((quoted ? quoted.replace(/''/g, '\'') : plain || '').toLowerCase());
    if (!cells) return false;
    // the numbers of the rows go up
    let [from, to] = [0, cells.rows.length];
    while (from < to) {
      const middle = (from + to) >> 1;
      if (cells.rows[middle] < Number(row)) from = middle + 1;
      else to = middle;
    }
    if (cells.rows[from] !== Number(row)) return false;
    const start = from ? cells.ends[from - 1] : 0;
    const at = cells.cols.subarray(start, cells.ends[from]).indexOf(colCache.l2n(col));
    const type = at < 0 ? undefined : cells.types[start + at] & ~FORMULA;
    return type === SHARED || type === RESULT;
  };
};

// The sheets that are only a chart. An .xlsx keeps them in `preserved`
const MAX_CHART_SHEETS = 1000;

// What Windows says about the printer of a sheet, as a rel. The names get their numbers when it is saved
const printerOf = (data, Id = 'rIdPrinter') =>
  data.length > 0 && {
    Id,
    Type: `${RELATIONSHIPS}/printerSettings`,
    part: {
      name: 'xl/printerSettings/printerSettings1.bin',
      contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings',
      data,
      rels: [],
    },
  };

const pageOf = (sheet, printer) => {
  const setup = pageSetupOf(sheet);
  const {margins, paperSize, orientation, blackAndWhite, draft, firstPageNumber, useFirstPageNumber} = setup;
  const {oddHeader, oddFooter} = headerFooterOf(sheet) || {};
  const text = (tag, value) => value && `<${tag}>${utils.xmlEncode(value)}</${tag}>`;
  return [
    element('pageMargins', margins),
    sheet.paper &&
      element('pageSetup', {
        paperSize,
        firstPageNumber: useFirstPageNumber ? firstPageNumber : undefined,
        orientation,
        blackAndWhite: blackAndWhite ? 1 : undefined,
        draft: draft ? 1 : undefined,
        useFirstPageNumber: useFirstPageNumber ? 1 : undefined,
        'r:id': printer ? printer.Id : undefined,
      }),
    (oddHeader || oddFooter) &&
      element('headerFooter', {}, text('oddHeader', oddHeader), text('oddFooter', oddFooter)),
  ];
};

// The paper in a view of the user, for ./views.js
const viewPageOf = ({media}) => (view, Id) => {
  const [flags = 12] = view.pages || [];
  const headerFooter = headerFooterOf(view);
  const printer = view.printer !== undefined && printerOf(media[view.printer].data, Id);
  return {
    setup: pageSetupOf(view),
    texts: {...headerFooter, scaleWithDoc: !!(flags & 4), alignWithMargins: !!(flags & 8)},
    printer,
    ofChart: pageOf(view, printer),
  };
};

const chartsheetsOf = (book, charts, styles, hasMacros, drawIn, known) => {
  const chartsheets = [];
  const lost = new Set();
  const ids = book.filter(({isChart}) => !isChart).length;
  let before = 0;
  book.forEach(file => {
    const {isChart, meta: sheet, more} = file;
    if (!isChart) {
      before++;
      return;
    }
    const color = sheet.tabColor ? styles.fullColor(...sheet.tabColor) : isOn(sheet.tab) && styles.color(sheet.tab[0]);
    const {argb: rgb, theme, tint, indexed} = color || {};
    const isLocked = isOn(sheet.protect);
    const zoom = sheet.zoom && sheet.zoom[1] ? Math.round((sheet.zoom[0] * 100) / sheet.zoom[1]) : undefined;
    const printer = sheet.paper && printerOf(file.printer);
    const views = sheetViews(known ? more.views : [], {known, isChart, page: viewPageOf(file)});
    const {part, lost: unknown, near} =
      (chartsheets.length < MAX_CHART_SHEETS && charts.sheet(more.charts[0], {
        codeName: hasMacros ? sheet.codeName : undefined,
        tabColor: color && element('tabColor', {rgb, theme, tint, indexed}),
        zoom: zoom && Math.min(Math.max(zoom, 10), 400),
        protection:
          isLocked &&
          element('sheetProtection', {
            password: isOn(sheet.password) ? passwordOf(sheet.password[0]) : undefined,
            content: 1,
            objects: isOn(sheet.protectObjects) ? 1 : undefined,
          }),
        views: views.element,
        page: pageOf(sheet, printer),
      }, drawIn(file, more))) || {};
    if (unknown) sheet.notRead.push(['chartParts', unknown]);
    if (near) sheet.notRead.push(['chartLooks', near]);
    // the numbers of the sheets start with 1
    const after = part && Array.from({length: before}, (_, i) => i + 1);
    if (!part) {
      lost.add(file);
      return;
    }
    if (printer) part.rels.push(printer);
    part.rels.push(...views.rels);
    if (views.lost) sheet.notRead.push(['customViews', views.lost]);
    chartsheets.push({id: ids + chartsheets.length + 1, index: sheet.index, name: sheet.name, state: STATES[sheet.state] || 'visible', after, part});
  });
  return {chartsheets, lost};
};

module.exports = (workbook, found, options) => {
  const {meta, strings, runs, sheets: book, media: files, theme, macros, signature, attached} = found;
  const {ignoreNodes = []} = options || {};
  const ignores = name => ignoreNodes.includes(name);
  const styles = new Styles(meta);
  const sharedStrings = new Strings(strings, runs, styles);
  const date1904 = !!meta.date1904;
  const sheets = book.filter(({isChart}) => !isChart);
  const charts = new Charts({styles, fonts: meta.fonts, date1904, isText: textFinder(sheets)});

  const byIndex = new Map();
  const images = mediaOf(files);
  // without one there is the one of Excel 2007, that a file with that one does not have either
  const hasTheme = theme !== null;
  // draws what the user put in a chart
  const drawIn = ({isChart, meta: sheet, media}, {shapes, connections}) => size => {
    if (!shapes.length) return undefined;
    const drawing = new ChartDrawing({
      size,
      sheetName: isChart ? undefined : sheet.name,
      styles,
      images,
      media,
      hasTheme,
      usual: meta.usualShape,
      connections,
    });
    drawing.addAll(shapes);
    sheet.notRead.push(...drawing.notRead);
    return drawing.part;
  };
  const notes = [];
  const worksheets = sheets.map((file, i) => {
    const {meta: sheet, more, background, cells, rows: rowInfo, links} = file;
    const hyperlinkMap = {};
    if (!ignores('hyperlinks')) {
      for (let k = 0; k < links.length; k += 3) {
        const [row, col, link] = links.subarray(k, k + 3);
        hyperlinkMap[colCache.n2l(col) + row] = sheet.links[link];
      }
    }
    const rows = [];
    if (!ignores('sheetData')) rows.lazy = new Rows(cells, rowInfo, {styles, sharedStrings, date1904, hyperlinkMap});
    const cols = columnsOf(sheet, styles);
    const model = {
      id: i + 1,
      name: sheet.name,
      state: STATES[sheet.state] || 'visible',
      cols: ignores('cols') ? undefined : cols,
      rows,
      mergeCells: undefined,
      dataValidations: ignores('dataValidations') ? undefined : validationsOf(more.validations),
      properties: propertiesOf(sheet, styles),
      views: ignores('sheetViews') ? undefined : [viewOf(sheet)],
      pageSetup: pageSetupOf(sheet),
      headerFooter: headerFooterOf(sheet),
      hasFilter: sheet.hasFilter && !ignores('autoFilter'),
      media: [],
      sheetProtection: ignores('sheetProtection') ? null : protectionOf(sheet),
      tables: [],
      pivotTables: [],
      conditionalFormattings: [],
    };
    if (!ignores('conditionalFormatting')) {
      const {conditionalFormattings, lost} = conditionsOf(more.conditions, styles);
      model.conditionalFormattings = conditionalFormattings;
      if (lost) sheet.notRead.push(['conditionalFormattings', lost]);
    }
    if (more.shapes.length || more.notes.length || more.charts.length) {
      const grid = new Grid(file, cols);
      const byObject = new Map(more.charts.map(chart => [chart.object, chart]));
      let lost = byObject.size;
      let unknown = 0;
      let near = 0;
      const partOf = ({object}) => {
        const chart = byObject.get(object);
        const read = chart && charts.part(chart, drawIn(file, chart));
        if (!read) return undefined;
        // two shapes cannot have the same one
        byObject.delete(object);
        lost--;
        unknown += read.lost;
        near += read.near;
        return read.part;
      };
      const {usualShape: usual} = meta;
      const drawing = new Drawing({
        grid,
        styles,
        images,
        partOf,
        media: file.media,
        hasTheme,
        usual,
        connections: more.connections,
      });
      if (!ignores('drawing')) drawing.addAll(more.shapes);
      model.media = drawing.media;
      sheet.notRead.push(...drawing.notRead);
      if (lost && !ignores('drawing')) sheet.notRead.push(['charts', lost]);
      if (unknown) sheet.notRead.push(['chartParts', unknown]);
      if (near) sheet.notRead.push(['chartLooks', near]);
      const {element: controls, ...kept} = drawing.preserved || {};
      if (kept.drawing) model.preserved = {sheetName: sheet.name, ...kept};
      if (controls) model.preserved.elements = [controls];
      // a file may have more than one shape with the same number
      const boxes = new Map(more.shapes.filter(({kind}) => kind === 25).map(shape => [shape.id, shape]));
      // the text is in the box, but for Excel 5.0 that has no boxes
      const known = more.notes.filter(note => note[5] !== undefined || boxes.has(note[3]));
      if (known.length < more.notes.length) sheet.notRead.push(['comments', more.notes.length - known.length]);
      notes[i] = known.map(note => [note[0], note[1], noteOf(note, boxes.get(note[3]), grid, styles)]);
    }
    if (background) model.media.push({type: 'background', imageId: images.add(background)});
    byIndex.set(sheet.index, model);
    return model;
  });

  const {definedNames, lost} = readNames(meta.names, worksheets, byIndex, macros.length > 0);
  if (lost) meta.notRead.push(['definedNames', lost]);

  // the numbers that say how to calculate are in every sheet
  const preserved = {elements: workbookElements(meta, sheets[0].meta)};
  const looks = [];
  const usedLooks = new Map();
  const dxfs = {
    dxfOf: bytes => looks.push(styles.differential(Buffer.from(bytes, 'hex'))) - 1,
    // undefined if it is not there or does not have that part
    lookOf: (index, part) => {
      const key = `${part}${index}`;
      if (!usedLooks.has(key)) {
        const look = lookOf(Buffer.from(meta.ownLooks[index] || '', 'hex'), styles);
        usedLooks.set(key, look && look[part] ? looks.push({[part]: look[part], isExact: true}) - 1 : undefined);
      }
      return usedLooks.get(key);
    },
  };
  if (theme === null) meta.notRead.push(['theme', 1]);
  // the views that the user made
  const ownViews = !ignores('customSheetViews') && new Set(meta.views.map(([guid]) => guid));
  const nameOf = new Map(meta.names.map(([name, sheet, , , text]) => [`${sheet} ${name.toLowerCase()}`, text]));
  const filterRangeOf = ({index}) => guid => {
    const name = `Z_${guid.slice(1, -1).replace(/-/g, '_')}_.wvu.FilterData`.toLowerCase();
    const [range] = rangesOf(nameOf.get(`${index + 1} ${name}`) || '') || [];
    return range && plainRange(range);
  };
  worksheets.forEach((worksheet, i) => {
    const {meta: sheet, more} = sheets[i];
    const {elements, lost: notRead} = sheetElements({...sheet, biff8: meta.biff8}, more, worksheet.autoFilter, dxfs);
    sheet.notRead.push(...notRead);
    const {elements: known = []} = worksheet.preserved || {};
    elements.push(...known);
    const phonetic = sheet.phonetic && phoneticOf(sheet.phonetic, sheets[i].cells, styles);
    if (phonetic) {
      const {element: own, font: phoneticFont, cells} = phonetic;
      elements.push(own);
      worksheet.preserved = {...worksheet.preserved, phoneticFont, cells};
    }
    const printer = printerOf(sheets[i].printer);
    if (printer) elements.push(element('pageSetup', {'xmlns:r': RELATIONSHIPS, 'r:id': printer.Id}));
    const own = sheetViews(ownViews ? more.views : [], {
      known: ownViews,
      page: viewPageOf(sheets[i]),
      filterRange: filterRangeOf(sheet),
      looks: dxfs,
    });
    if (own.element) elements.push(own.element);
    if (own.lost) sheet.notRead.push(['customViews', own.lost]);
    if (printer || own.rels.length) {
      const {rels = []} = worksheet.preserved || {};
      worksheet.preserved = {...worksheet.preserved, rels: rels.concat(printer || [], own.rels)};
    }
    if (elements.length) worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved, elements};
    if (worksheet.preserved) preserved.sheetNames = worksheets.map(({name}) => name);
  });
  if (looks.length) {
    const xform = new DxfXform();
    const exactOf = look => (originOf(look) || {exact: look}).exact;
    preserved.styles = {dxfs: looks.map(look => ({xml: xform.toXml(exactOf(look))})), elements: []};
  }

  if (meta.phonetics.length) {
    const {texts, fonts, lost: damaged} = phoneticsOf(meta.phonetics, sharedStrings, styles);
    if (texts.length) preserved.phonetics = {texts, fonts};
    if (damaged) meta.notRead.push(['phonetics', damaged]);
  }

  // An .xlsm has them as a file, and they find their sheet by its name in the code
  if (macros.length) {
    preserved.macros = {name: 'xl/vbaProject.bin', contentType: VBA_TYPE, data: macros, rels: []};
    if (signature.length) {
      const part = {name: 'xl/vbaProjectSignature.bin', contentType: `${VBA_TYPE}Signature`, data: signature, rels: []};
      preserved.macros.rels.push({Id: 'rId1', Type: `${RelType.VbaProject}Signature`, part});
    }
    if (meta.codeName) preserved.codeName = meta.codeName;
    preserved.sheetNames = worksheets.map(({name}) => name);
    worksheets.forEach((worksheet, i) => {
      const {codeName} = sheets[i].meta;
      if (codeName) worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved, codeName};
    });
  }

  const {chartsheets, lost: lostSheets} = chartsheetsOf(book, charts, styles, macros.length > 0, drawIn, ownViews);
  if (chartsheets.length) {
    preserved.chartsheets = chartsheets;
    preserved.sheetNames = worksheets.map(({name}) => name);
  }
  if (lostSheets.size) meta.notRead.push(['chartSheets', lostSheets.size]);
  if (ownViews && ownViews.size) {
    // a view has a number for each sheet, and the workbook a list of them
    const indexes = new Map((meta.sheetIds || []).map((number, index) => [number, index]).reverse());
    const chartsByIndex = new Map(chartsheets.map(sheet => [sheet.index, sheet]));
    const idOf = number => {
      const index = indexes.get(number);
      return (byIndex.get(index) || chartsByIndex.get(index) || worksheets[0]).id;
    };
    preserved.elements.push(workbookViews(meta.views, idOf));
    if (ownViews.size < meta.views.length) meta.notRead.push(['customViews', meta.views.length - ownViews.size]);
  }
  // the formulas of a chart follow a sheet with a new name, if it knows the old one
  if (preserved.sheetNames) {
    worksheets.forEach(worksheet => {
      worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved};
    });
  }

  // the first sheet of the window and the one in front, without the sheets that are not here
  const seen = book.filter(sheet => !lostSheets.has(sheet));
  const place = index => Math.max(0, seen.findIndex(sheet => sheet.meta.index >= index));
  const [x, y, width, height, flags, active, first] = meta.window || [];
  const view = meta.window && {
    x,
    y,
    width: width || 25000,
    height: height || 10000,
    visibility: flags & 1 ? 'hidden' : 'visible',
    firstSheet: place(first),
    activeTab: place(active),
  };

  const {rels: attachedRels, lost: lostXml} = attachedOf(attached);
  if (attachedRels.length) preserved.rels = attachedRels;
  if (lostXml) meta.notRead.push(['attachedXml', lostXml]);

  const {custom, ...props} = meta.props;
  if (custom) preserved.rootRels = [userPropertiesOf(custom)];
  DATES.forEach(name => {
    if (props[name] === undefined) return;
    const date = new Date(props[name]);
    if (Number.isNaN(date.getTime()) || !props[name]) delete props[name];
    else props[name] = date;
  });

  const model = {
    ...props,
    created: props.created || workbook.created,
    modified: props.modified || workbook.modified,
    revision: parseInt(props.revision, 10) || undefined,
    properties: {date1904},
    calcProperties: {},
    worksheets,
    sheets: worksheets,
    definedNames,
    views: view ? [view] : undefined,
    media: images.media,
    defaultFont: styles.defaultFont,
    fileStyles: styles.fileStyles,
    isFile: true,
  };
  if (theme) model.themes = {theme1: theme};
  // the elements are always there, also if there are none
  if (Object.keys(preserved).length > 1 || preserved.elements.length) model.preserved = preserved;
  try {
    workbook.model = model;
  } catch (error) {
    // the names of the sheets: ExcelJS does not take an empty one, nor the same one twice
    throw new Error(`The .xls file cannot be read: ${error.message}`);
  }
  sheets.forEach(({meta: sheet, merges}, i) => {
    const worksheet = workbook.getWorksheet(i + 1);
    if (!ignores('mergeCells')) mergeCells(worksheet, merges);
    (notes[i] || []).forEach(([row, col, note]) => {
      if (col < 16384) worksheet.getCell(row + 1, col + 1).note = note;
    });
    if (sheet.rowBreaks && !ignores('rowBreaks')) {
      const breaks = [];
      for (let k = 0; k < sheet.rowBreaks.length; k += meta.biff8 ? 3 : 1) {
        breaks.push({id: sheet.rowBreaks[k], max: 16838, min: 0, man: 1});
      }
      worksheet.rowBreaks = breaks;
    }
  });
  workbook.warnings = book.reduce(
    (list, {meta: sheet}) => list.concat(warningsOf(sheet.notRead, sheet.name)),
    warningsOf(meta.notRead)
  );
  return workbook;
};
