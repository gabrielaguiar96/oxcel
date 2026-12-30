// From what the Rust engine reads in an .xls to the model of a workbook
/* eslint-disable no-bitwise, max-classes-per-file */
const crypto = require('crypto');
const Range = require('../doc/range');
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const RangeIndex = require('../utils/range-index');
const Enums = require('../doc/enums');
const {LazyRows} = require('../xlsx/fast-read');
const {NUMBER, SHARED, RESULT, FORMULA, Refusal} = require('../engine/types');
const {isLimit} = require('../engine/limits');
const DxfXform = require('../xlsx/xform/style/dxf-xform');
const DefinedNamesXform = require('../xlsx/xform/book/defined-name-xform');
const NumFmtXform = require('../xlsx/xform/style/numfmt-xform');
const RelType = require('../xlsx/rel-type');
const {originOf} = require('../xlsx/keep/styles');
const Styles = require('./styles');
const {Drawing, noteOf, imagePart} = require('./drawing');
const {ShapeLooks} = require('./shapes');
const ChartDrawing = require('./chart-drawing');
const {Charts, pivotFinder} = require('./chart');
const {linksOf} = require('./links');
const {element} = require('./xml');
const {Grid, usualWidth} = require('./grid');
const {validationsOf, conditionsOf} = require('./rules');
const partsOfOthers = require('./other-sheets');
const {tablesOf, addTables} = require('./tables');
const {sheetElements, workbookElements, workbookProtectionOf, userPropertiesOf, passwordOf, placeOf, IN_QUERY} = require('./elements');
// what few files need
const lazy = require('../utils/lazy')({
  Phonetics: () => require('./phonetics'),
  attachedOf: () => require('./attached'),
  lookOf: () => require('./look'),
  Incomplete: () => require('../utils/incomplete'),
  Queries: () => require('./queries'),
  Pivots: () => require('./pivots'),
  Views: () => require('./views'),
  headerImages: () => require('./header-images').headerImages,
  Sources: () => require('./sources'),
  KeptPivots: () => require('../xlsx/keep/pivots'),
});

const {ValueType} = Enums;

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const VBA_TYPE = 'application/vnd.ms-office.vbaProject';
const STATES = ['visible', 'hidden', 'veryHidden'];
// as the engine says it
const WORKSHEET = 0;
const MACROS = 1;
// an .xls says it only in the options of a sheet
const DIALOG = 3;
const CHART = 2;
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

// The attributes that say how a what-if table finds its numbers, as in an .xlsx
const dataTableOf = ([flags, first, second]) => {
  const isOn = bit => (flags & bit ? '1' : undefined);
  const attributes = {
    dt2D: isOn(8),
    // one with two inputs has the one of the row first
    dtr: isOn(4 | 8),
    del1: isOn(16),
    del2: flags & 8 ? isOn(32) : undefined,
    r1: first || undefined,
    r2: second || undefined,
    ca: isOn(1),
  };
  return Object.fromEntries(Object.entries(attributes).filter(([, value]) => value !== undefined));
};

// The rows, but a date is what lib/xls/formats.js says, and only a number can be one. ExcelJS makes
// a date of a formula that gives '', and that is a wrong date
class Rows extends LazyRows {
  constructor(sheet, rows, options) {
    super({...sheet, attributes: []}, options);
    this.xlsStyles = options.styles;
    this.emptyText = '';
    this.attributes = new Map();
    const {dataTables} = options;
    if (dataTables.length) this.dataTables = new Map(dataTables.map(([at, ...table]) => [at, dataTableOf(table)]));
    for (let i = 0; i < rows.length; i += 4) {
      const [at, height, flags, style] = rows.subarray(i, i + 4);
      const entry = style && options.styles.get(style);
      this.attributes.set(at, {
        height: height ? height / 20 : NaN,
        hidden: !!(flags & 32),
        outlineLevel: flags & 7,
        style: entry && this.rowStyleOf(entry.style),
      });
      if (height && !(flags & 64)) this._addAuto(at);
    }
  }

  styleOf(id) {
    let entry = this.styleCache[id];
    if (!entry) {
      const {style, isDate = false} = (id && this.styles.get(id)) || {};
      const isDay = isDate && !this.options.date1904 && utils.isDayFmt(style.numFmt);
      entry = this.styleCache[id] = {style, isDate, isDay, snapshot: style};
    }
    return entry;
  }

  // what CellXform.reconcile does for the cells of an .xlsx
  reconciled(i, address, formula) {
    const model = this.modelOf(i, address, formula);
    const id = model.styleId || 0;
    const {style, isDate} = this.styleOf(id);
    const type = this.sheet.types[i];
    model.styleId = undefined;
    if (style) model.style = style;
    if (model.shareType === 'dataTable') model.dataTable = this.dataTables.get(address);

    const field = type & FORMULA ? 'result' : 'value';
    // the part of a sheet with macros has the numbers
    if (isDate && !this.options.isMacro && (type & ~FORMULA) === NUMBER) {
      model[field] = this.toDate(model[field], id);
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

// The formats that filters and tables find by their number
class Looks {
  // `own` is the list of the workbook
  constructor(styles, own) {
    this.styles = styles;
    this.own = own;
    this.list = [];
    this.ids = new Map();
    this.formats = new Map();
    this.xform = new DxfXform();
  }

  // undefined if there is none
  idOf(bytes) {
    if (!bytes) return undefined;
    if (!this.ids.has(bytes)) {
      this.ids.set(bytes, this.list.length);
      this.list.push({xml: this.xmlOf(this.styles.differential(Buffer.from(bytes, 'hex')))});
    }
    return this.ids.get(bytes);
  }

  // the fill or the font of one of the workbook. undefined if it is not there or does not have that part
  idOfOwn(index, part) {
    const key = `${part}${index}`;
    if (!this.ids.has(key)) {
      const look = lazy.lookOf(Buffer.from(this.own[index] || '', 'hex'), this.styles);
      const isThere = !!(look && look[part]);
      this.ids.set(key, isThere ? this.list.length : undefined);
      if (isThere) this.list.push({xml: this.xmlOf({[part]: look[part], isExact: true})});
    }
    return this.ids.get(key);
  }

  xmlOf(look) {
    const {exact} = originOf(look) || {exact: look};
    const {numFmt} = exact;
    if (!numFmt) return this.xform.toXml(exact);
    let numFmtId = NumFmtXform.getDefaultFmtId(numFmt);
    if (numFmtId === undefined) {
      // far from those that the cells have
      if (!this.formats.has(numFmt)) this.formats.set(numFmt, 10000 + this.formats.size);
      numFmtId = this.formats.get(numFmt);
    }
    return this.xform.toXml({...exact, numFmtId});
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

// The color of the lines between the cells, as a number, if they have not the one that they always have.
// Excel 5.0 has red, green and blue
const gridColorOf = ({view = [], notRead}, isBiff8, styles) => {
  const [flags, , , low = 64, high = 0] = view;
  if (flags === undefined || flags & 32) return undefined;
  const {argb} = (isBiff8 ? styles.color(low) : styles.fullColor(2, low + (high * 65536))) || {};
  if (!argb) return undefined;
  if (!styles.isUsual(argb)) notRead.push(['gridColors', 1]);
  return styles.indexOf(argb);
};

const pageSetupOf = meta => {
  const setup = {fitToPage: !!(meta.options && meta.options[0] & 0x100)};
  const [paper, scale, first, width, height, flags, dpi, dpiY, header, footer, copies] = meta.paper || [];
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
      cellComments: has(5) ? (has(9) && 'atEnd') || 'asDisplayed' : 'None',
      errors: ['displayed', 'blank', 'dash', 'NA'][(flags >> 10) & 3],
      // Excel does not open an .xlsx with other numbers, that only a damaged file has
      scale: isKnown && scale >= 10 && scale <= 400 ? scale : 100,
      fitToWidth: width,
      fitToHeight: height,
      firstPageNumber: has(7) ? first : 1,
      useFirstPageNumber: has(7),
    });
    if (isKnown && copies > 1 && copies <= 32767) setup.copies = copies;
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
  if (!meta.defaultHeight || !(meta.defaultHeight[0] & 1)) {
    utils.hide(properties, 'autoRowHeight', properties.defaultRowHeight);
  }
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
      // IV is the last column of an .xls. What goes up to it goes up to the last one of an .xlsx too, as in Excel
      if (max === 255) column.isToEnd = true;
      const entry = styles.get(style + 1);
      if (entry) column.style = entry.style;
      if (!(flags & 2)) column.customWidth = false;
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
  repairs: 'The file is damaged. A sheet was not where the file says, or something about how the sheets look, print or calculate is cut or had a wrong length. The cells are there',
  sheetNames: 'Some sheets have a new name, because they had none, or one that another sheet has too',
  styles: 'Some fonts, number formats or looks of cells are damaged. The cells have what could be read of them',
  sizes: 'The size and the look of some rows or columns are not read, because they are damaged',
  headers: 'Some headers or footers are not read, because they are damaged',
  chartParts: 'Some charts are read without a part of them: a theme of their own that is damaged, the place of a label that the user moved, a formula that is not known, the pivot table that it shows, something that is cut, or a look of Excel 2007',
  chartLooks: 'Some charts are close to the file, and not the same: a label of a pie or a doughnut that the user moved, or a gradient that an .xlsx does not have',
  chartSizes: 'A sheet that is only a chart was printed with the form or the size of the chart. An .xlsx has no place for that, so the chart fills the page',
  charts: 'Some charts are not read, because they have nothing to show or are damaged',
  gridColors: 'The lines between the cells have a color that is not in the list of an .xlsx. They have the one that is most like it',
  dialogSheets: 'Dialog sheets of Excel 5.0 and 95 that are damaged are not read',
  dialogSheetParts: 'Some things of a dialog sheet are not read, because Excel has none of them in such a sheet: cells, comments, hyperlinks and all that is about cells',
  chartSheets: 'Some sheets that are only a chart are not read, because they have nothing to show or are damaged',
  macroSheets: 'Sheets with macros (VBA) of Excel 5.0 or 95 are not read, nor are those of Excel 4.0 that are damaged',
  macroSheetParts: 'Some things of a sheet with macros of Excel 4.0 are not read, because Excel has none of them in such a sheet: merged cells, hyperlinks, data validations, conditional formats, scenarios, ranges with a password, watched cells, tables and errors to ignore',
  sharedWorkbook: 'The history of changes and the users of a shared workbook are not read',
  template: 'The file is a template. The one that you save is not',
  phonetics: 'Some texts are read without how to say them in Japanese, because that is damaged',
  printerSettings: 'What a printer of a Mac or of an old Windows says is not read. The paper, the margins and the scale are there',
  attachedXml: 'Some of the XML that a program put in the file is not read, because it is damaged',
  properties: 'The title, the author and other properties of the file are not read, because they are damaged',
  webOptions: 'How to publish the file as a web page is not read',
  macros: 'The macros are not read, because they are of Excel 5.0 or 95, or damaged',
  comments: 'Some comments are not read, because the box with their text is not there or they are damaged',
  images: 'Some images are not read, because their kind is not known or they are damaged',
  shapes: 'Some shapes are not read: WordArt without words, those that have no place, and those that are damaged',
  shapeLocks: 'Some shapes in a chart were not locked or not printed, and now they are as the others, because an .xlsx cannot say it',
  shapeParts: 'Some shapes are read without a part of them: a look in three dimensions, WordArt that is in a mirror or in a form that an .xlsx does not have, a shadow or a pattern that an .xlsx does not have, the exact room between the letters of WordArt, what Excel 2007 says about them and is damaged or not known, or a macro, a cell or another shape that they use and that is not known',
  formControls: 'Some form controls are not read: those that are damaged, those in a chart, and the frame of a dialog in another sheet',
  controlParts: 'Some controls, like buttons and lists, and some documents of other programs are read without a part of them: a cell, a list or a macro that they use and that is not known, the group that they were in, or the license of an ActiveX control that is damaged',
  embeddedObjects: 'Some documents of other programs and ActiveX controls are read only as a picture: those in a chart or in a sheet with macros, those that are a link to a part of a document or to a program, pictures of cells that are not known, and those that are damaged',
  dataValidations: 'Some data validations are not read, because their formulas are not known',
  conditionalFormattings: 'Some conditional formats are not read, because the file has only a part of them, or they are of a kind or have a formula that is not known',
  pivotTables: 'Some pivot tables are not read, because they are damaged or of Excel 5.0 or 95, their data is in a cube or comes from scenarios, or a formula for an item uses a date. Their cells are there as values',
  pivotCaches: 'Some data that no pivot table shows is not read, because it is damaged or its source is a cube or the scenarios of a sheet',
  pivotParts: 'Some pivot tables are read without a part of them: the looks that a user gave to it or its conditional formats, which the cells have until Excel calculates the table again, a filter of a field, or a parameter of the query for their data',
  tables: 'Some tables are not read, because they are damaged, two are in the same place, the names of their columns are not in the first row, or they are one cell with a value of an XML file. Their cells are there',
  tableParts: 'Some tables are read without a part of them: a filter that is not known, the formula of a column or of a total that is not in its cells, their query, or their connection with a SharePoint list or an XML file',
  tableStyles: 'The styles that a user made for tables are not read. The tables that use one look plain',
  scenarios: 'Some scenarios are not read, because they are damaged',
  dataTables: 'Some what-if data tables are not read, because they are damaged. Their cells have the last result',
  filterCriteria: 'Some criteria of an autofilter are not read, because they are damaged. The range of the filter is there, and the same rows are hidden',
  headerImages: 'Some images in the header or footer are not read, because they are damaged, of a kind that is not known, or on the page of a chart',
  customViews: 'Some of the views that a user made are read without a part of them, or not at all, because they are damaged or have a picture in the header',
  externalLinks: 'Some links to other workbooks or programs are not read, because they are damaged or of a kind that is not known',
  externalNames: 'Some names of other workbooks or of their sheets have ( ) or a line in the place of [ ], or of \\ in a sheet, because Excel repairs an .xlsx with them. If the other file has such a name, give it the new one too',
  externalPlaces: 'The file does not say where some of the other workbooks are that it uses. The last values from them are there',
  externalDocuments: 'Some links to a document of another program are read without the copy of it that Excel had. The link, the picture in the sheet and the last values are there',
  externalValues: 'Some of the last values of cells of other workbooks, or of documents of other programs, are not read, because they are damaged',
  externalFormulas: 'Some formulas that use another workbook are not read, because it is not known which one. Their cells have the last result',
  pivotFormulas: 'Formulas with GETPIVOTDATA are not read, because no pivot table of the file is. Their cells have the last result',
  consolidation: 'Some of the ranges that a sheet consolidates are not read, because they are damaged or not in the workbook. Their results are there',
  queryTables: 'Some queries to other data are not read, because they are damaged or of Excel 5.0 or 95. Their cells have the last result',
  queryParts: 'Some queries to other data are read without a part of them: a parameter with a cell that is not known, a list of tables of a page or an order that is not known, the characters of a text file, which the file says with a number that only Excel knows, their range, because it has no name, or what is damaged',
  connections: 'Some connections to other data are not read, because they are damaged',
  smartTags: 'Smart tags are not read',
  features: 'Some ranges with a password or with errors to ignore are not read, because they are damaged',
  permissions: 'Some ranges that users change without a password are read without the list of those users, because it is damaged or of a kind that is not known',
  sorts: 'How some ranges were sorted is not read, because the file only has the names of the columns, a color is not there, or it was by the strokes or the sound of Chinese letters. The rows are in that order',
  theme: 'The theme is not read, because it is damaged. The colors that use it may look different',
  themePictures: 'The theme is read without its pictures, because they are damaged or not there',
  formulas: 'Some formulas are not known. Their cells have the last result',
  definedNames: 'Names of macros, and names with formulas that are not known are not read',
  renamedNames: 'Some names have another form now: one like TAX2010 is a cell in an .xlsx, so it is _TAX2010, and one with a space or a sign that Excel does not take has a line in its place. The macros, or a text for INDIRECT, may still use the old name, and then they find that cell and not the name',
  renamedSheets: 'The sheet has another name now: Excel takes up to 31 letters, and none of * ? : / \\ [ ]. The macros, or a text for INDIRECT, may still use the old one',
  longTexts: 'Some texts have more than the 32767 letters that Excel takes in a cell. They are read whole, but Excel repairs an .xlsx with them, and cuts them',
  hyperlinks: 'Some hyperlinks are not read, because they are damaged or of a kind that is not known',
  overlappingHyperlinks: 'Some cells had more than one hyperlink. An .xlsx has one for each cell, so only the last one is there',
  mergedCells: 'Some merged cells are not read, because they overlap others or are not valid',
};

// one for each kind: the engine and the rest of this file may both have found some
const warningsOf = (notRead, worksheet) => {
  const counts = new Map();
  notRead.forEach(([feature, count]) => count && counts.set(feature, (counts.get(feature) || 0) + count));
  return Array.from(counts, ([feature, count]) => ({
    feature,
    ...(worksheet && {worksheet}),
    count,
    message: MESSAGES[feature],
  }));
};

const renamedOf = ({name: worksheet, was}) => {
  if (was === undefined) return [];
  const message = `${MESSAGES.renamedSheets}. It was "${was}"`;
  return [{feature: 'renamedSheets', worksheet, count: 1, message}];
};

// The names go to the workbook, and those with a meaning for Excel to the sheets
const readNames = ({names, biff8}, worksheets, byIndex, hasMacros) => {
  const definedNames = [];
  // those that only a sheet that is no worksheet has, by its place in the file
  const others = new Map();
  const known = new Map();
  // those with a formula that is not known, such as one about a sheet that is not read
  const unread = [];
  let lost = 0;
  names.forEach(([name, sheet, isBuiltIn, isHidden, text, comment, flags = 0, shortcut = 0]) => {
    // a function of VBA
    if (text === 0 && hasMacros) return;
    // a function that is newer than the format has a hidden name
    if (isHidden && /^_xlfn/i.test(name)) return;
    // Excel has no such name: some formula uses it, and gives #NAME?
    if (text === '') return;
    // LibreOffice writes them so if they are not $A$1:$F$20 but $A1:$F20, which is what ExcelJS puts
    // in an .xlsx
    if (name.startsWith('_xlnm.')) {
      name = name.slice(6);
      isBuiltIn = true;
      text = text && text.replace(/(\$[A-Z]+)(\d+)(?=:|,|$)/g, '$1$$$2');
    }
    // Excel 5.0 has no number for this one, as it has for the others
    if (!biff8 && isHidden && name === '_FilterDatabase') isBuiltIn = true;
    const ranges = text && !DefinedNamesXform.isOfOtherFile({formula: text}) ? rangesOf(text) : null;
    const worksheet = byIndex.get(sheet - 1);
    const isOther = !!sheet && !worksheets.includes(worksheet);
    if (isBuiltIn) {
      // the range of a filter has a name that oxcel does not need, and some programs have it twice
      if (name === '_FilterDatabase') {
        if (worksheet && ranges && worksheet.hasFilter) worksheet.autoFilter = plainRange(ranges[0]);
        if (!isOther) return;
      }
      if (name === 'Print_Area' && worksheet && !isOther && ranges) {
        worksheet.pageSetup.printArea = ranges.map(plainRange).join('&&');
        return;
      }
      if (name === 'Print_Titles' && worksheet && !isOther && text) {
        const [, rows] = /!(\$\d+:\$\d+)/.exec(text) || [];
        const [, columns] = /!(\$[A-Z]+:\$[A-Z]+)/.exec(text) || [];
        if (rows) worksheet.pageSetup.printTitlesRow = rows.replace(/\$/g, '');
        if (columns) worksheet.pageSetup.printTitlesColumn = columns.replace(/\$/g, '');
        if (rows || columns) return;
      }
      name = `_xlnm.${name}`;
    }
    const key = `${sheet} ${name.toLowerCase()}`;
    if (!text || known.has(key)) {
      if (!text || known.get(key) !== text) lost++;
      if (text === null && !isOther) unread.push({name, ...(sheet && {localSheetId: worksheets.indexOf(worksheet)})});
      return;
    }
    known.set(key, text);
    // see lib/doc/defined-names.js
    const definedName = {name, ranges: ranges || []};
    if (!ranges) definedName.formula = text;
    if (sheet && !isOther) definedName.localSheetId = worksheets.indexOf(worksheet);
    // MS-XLS 2.4.150
    const attributes = {
      ...(isHidden && {hidden: '1'}),
      ...(comment && {comment}),
      ...(flags & 2 && {function: '1'}),
      ...(flags & 4 && {vbProcedure: '1'}),
      ...((flags & 12) === 8 && {xlm: '1'}),
      ...(flags >> 6 && {functionGroupId: String(flags >> 6)}),
      ...(shortcut && {shortcutKey: String.fromCharCode(shortcut)}),
    };
    if (Object.keys(attributes).length) definedName.attributes = attributes;
    if (!isOther) {
      definedNames.push(definedName);
      return;
    }
    if (!others.has(sheet - 1)) others.set(sheet - 1, []);
    const {attributes: own} = definedName;
    others.get(sheet - 1).push({name, formula: text, ...(own && {attributes: own})});
  });
  return {definedNames, others, unread, lost};
};

// The links that a cell does not have in its value, as the ones of an .xlsx in lib/xlsx/keep/links.js:
// of many cells, of a formula, and of a cell that is not in the file or that is under a merged one.
// `replace` gets one that another one takes the place of
const keepLinks = (sheet, links, merges, replace) => {
  const kept = sheet.linkRanges.slice();
  if (merges.length && links.length) {
    const known = new Set(kept.map(([link]) => link));
    const index = new RangeIndex();
    for (let i = 0; i < merges.length; i += 4) {
      const [top, left, bottom, right] = merges.subarray(i, i + 4);
      index.add({top, left, bottom, right});
    }
    for (let k = 0; k < links.length; k += 3) {
      const [row, col, link] = links.subarray(k, k + 3);
      const merged = !known.has(link) && index.findAt(row, col);
      if (merged && (merged.top !== row || merged.left !== col)) kept.push([link, row, col, row, col]);
    }
  }
  // the last one of each place
  const byRef = new Map();
  kept.forEach(([link, top, left, bottom, right]) => {
    const isCell = top === bottom && left === right;
    const ref = isCell ? colCache.encode(top, left) : colCache.encode(top, left, bottom, right);
    const before = byRef.get(ref);
    if (before) replace(before, sheet.links[link]);
    byRef.set(ref, sheet.links[link]);
  });
  return Array.from(byRef, ([ref, [hyperlink, tooltip]]) => ({ref, hyperlink, ...(tooltip && {tooltip})}));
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
    const range = new Range(top, left, bottom, right);
    worksheet._merges[master.address] = range;
    worksheet._mergeIndex.add(range);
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

// what the part of a sheet with macros has no place for, and that of a dialog
const NOT_IN = {
  [MACROS]: /^<(?:protectedRanges|scenarios|cellWatches|ignoredErrors)\b/,
  [DIALOG]: /^<(?!sheet(?:Pr|View|FormatPr|Protection)|customSheetViews|print|page|headerFooter|legacyDrawingHF)/,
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
  const {margins, paperSize, orientation, blackAndWhite, draft, firstPageNumber, useFirstPageNumber, copies} = setup;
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
        copies,
        'r:id': printer ? printer.Id : undefined,
      }),
    (oddHeader || oddFooter) &&
      element('headerFooter', {}, text('oddHeader', oddHeader), text('oddFooter', oddFooter)),
  ];
};

// The same for a chart in a sheet, for when it is printed alone
const chartPageOf = meta => {
  const {margins: {left: l, right: r, top: t, bottom: b, header, footer}, ...setup} = pageSetupOf(meta);
  const {differentFirst, differentOddEven, ...texts} = headerFooterOf(meta) || {};
  const [flags = 12] = meta.pages || [];
  const {paperSize, firstPageNumber, useFirstPageNumber, orientation, blackAndWhite, draft, copies} = setup;
  const one = is => (is ? 1 : undefined);
  return element('c:printSettings', {},
    element('c:headerFooter', {
      alignWithMargins: flags & 8 ? undefined : 0,
      differentOddEven: one(differentOddEven),
      differentFirst: one(differentFirst),
    }, ...['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter']
      .filter(name => texts[name])
      .map(name => `<c:${name}>${utils.xmlEncode(texts[name])}</c:${name}>`)),
    element('c:pageMargins', {b, l, r, t, header, footer}),
    element('c:pageSetup', meta.paper ? {
      paperSize,
      firstPageNumber: useFirstPageNumber ? firstPageNumber : undefined,
      orientation,
      blackAndWhite: one(blackAndWhite),
      draft: one(draft),
      useFirstPageNumber: one(useFirstPageNumber),
      copies,
    } : {}));
};

// The styles that new tables and pivot tables get, as an element of the styles. One that a user made is not read
const newStylesOf = ([table, pivot] = []) => {
  const isOfExcel = (kind, name) => new RegExp(`^${kind}Style(?:Light|Medium|Dark)\\d+$`).test(name);
  const isKnown = isOfExcel('Table', table) && isOfExcel('Pivot', pivot);
  if (!isKnown || (table === 'TableStyleMedium2' && pivot === 'PivotStyleLight16')) return undefined;
  return element('tableStyles', {defaultTableStyle: table, defaultPivotStyle: pivot});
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

const NO_VIEWS = {rels: [], lost: 0};
const viewsOf = (views, how) => (how.known && views.length ? lazy.Views.sheetViews(views, how) : NO_VIEWS);

// `otherParts` has those with macros. A sheet has `names` of its own
const otherSheetsOf = (book, {charts, styles, hasMacros, drawIn, otherParts, names, known, headerOf}) => {
  const chartsheets = [];
  const lost = new Set();
  const ids = book.filter(({kind}) => kind === WORKSHEET).length;
  let before = 0;
  book.forEach(file => {
    const {kind, meta: sheet, more} = file;
    if (kind === WORKSHEET) {
      before++;
      return;
    }
    const add = found => {
      // the numbers of the sheets start with 1
      const after = Array.from({length: before}, (_, i) => i + 1);
      const own = names.get(sheet.index);
      const state = STATES[sheet.state] || 'visible';
      const id = ids + chartsheets.length + 1;
      chartsheets.push({id, index: sheet.index, name: sheet.name, state, after, ...found, ...(own && {names: own})});
    };
    if (kind === MACROS || kind === DIALOG) {
      if (otherParts.has(file)) add(otherParts.get(file));
      else lost.add(file);
      return;
    }
    const color = sheet.tabColor ? styles.fullColor(...sheet.tabColor) : isOn(sheet.tab) && styles.color(sheet.tab[0]);
    const {argb: rgb, theme, tint, indexed} = color || {};
    const isLocked = isOn(sheet.protect);
    const zoom = sheet.zoom && sheet.zoom[1] ? Math.round((sheet.zoom[0] * 100) / sheet.zoom[1]) : undefined;
    const printer = sheet.paper && printerOf(file.printer);
    const views = viewsOf(more.views, {known, isChart: true, page: viewPageOf(file)});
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
        header: headerOf(file),
      }, drawIn(file, more))) || {};
    if (unknown) sheet.notRead.push(['chartParts', unknown]);
    if (near) sheet.notRead.push(['chartLooks', near]);
    // 2 keeps its form, and 3 has the size that it says
    if (isOn(sheet.printSize) && sheet.printSize[0] > 1) sheet.notRead.push(['chartSizes', 1]);
    if (!part) {
      lost.add(file);
      return;
    }
    if (printer) part.rels.push(printer);
    part.rels.push(...views.rels);
    if (views.lost) sheet.notRead.push(['customViews', views.lost]);
    add({part});
  });
  return {chartsheets, lost};
};

// Whether there is a name for the range of a query in a sheet
const nameFinder = (definedNames, nameOf) => {
  const bySheet = new Map();
  definedNames.forEach(({name, localSheetId}) => {
    if (!bySheet.has(localSheetId)) bySheet.set(localSheetId, new Set());
    bySheet.get(localSheetId).add(nameOf(name));
  });
  return sheet => name => [sheet, undefined].some(id => bySheet.has(id) && bySheet.get(id).has(name));
};

module.exports = async (workbook, found, options) => {
  const {meta, strings, runs, sheets: book, media: files, caches, theme, macros, signature, attached} = found;
  const {ignoreNodes = []} = options || {};
  const ignores = name => ignoreNodes.includes(name);
  const styles = new Styles(meta);
  const sharedStrings = new Strings(strings, runs, styles);
  const date1904 = !!meta.date1904;
  book.forEach(file => {
    const [flags] = file.meta.options || [];
    if (file.kind === WORKSHEET && flags & 16) file.kind = DIALOG;
  });
  const sheets = book.filter(({kind}) => kind === WORKSHEET);
  const otherSheets = book.filter(({kind}) => kind === MACROS || kind === DIALOG);
  const charts = new Charts({
    styles,
    fonts: meta.fonts,
    date1904,
    isText: textFinder(sheets),
    pivotIn: pivotFinder(sheets.map(({meta: {name}, more}) => [name, more.pivots])),
  });

  const byIndex = new Map();
  const images = mediaOf(files.slice(0, meta.pictures));
  const headerFiles = files.slice(meta.pictures);
  // the pictures of its header and footer
  const headerOf = file => {
    const {meta: sheet, more} = file;
    if (!more.headers.length || ignores('legacyDrawingHF')) return undefined;
    const shapeLooks = new ShapeLooks(styles);
    const header = lazy.headerImages(more.headers, sheet.index + 1, {
      mediumOf: number => {
        const known = headerFiles[number - 1];
        return known && known.extension ? images.media[images.idOfFile(known)] : undefined;
      },
      partOf: imagePart,
      colorOf: value => shapeLooks.propertyColor(value),
    });
    if (header.lost) sheet.notRead.push(['headerImages', header.lost]);
    return header.element && header;
  };
  // without one there is the one of Excel 2007, that a file with that one does not have either
  const hasTheme = theme !== null;
  // draws what the user put in a chart
  const drawIn = ({kind, meta: sheet, media}, {shapes, connections}) => size => {
    if (!shapes.length) return undefined;
    const drawing = new ChartDrawing({
      size,
      sheetName: kind === CHART ? undefined : sheet.name,
      styles,
      images,
      media,
      hasTheme,
      usual: meta.usualShape,
      renamed: meta.renamed,
      connections,
    });
    drawing.addAll(shapes);
    sheet.notRead.push(...drawing.notRead);
    return drawing.part;
  };
  const notes = new Map();
  const modelOf = (file, i) => {
    const isDialog = file.kind === DIALOG;
    const isMacro = file.kind === MACROS;
    const isOther = isDialog || isMacro;
    const {meta: sheet, more, background, cells, rows: rowInfo, links, merges} = file;
    const hyperlinkMap = {};
    let keptLinks = [];
    // each link that is not in all of its cells, because of a later one that is not the same
    const replaced = new Set();
    const replace = (link, other) => {
      if (link[0] !== other[0] || link[1] !== other[1]) replaced.add(link);
    };
    if (!ignores('hyperlinks') && !isOther) {
      // the last place, because one after it is new
      let last = 0;
      for (let k = 0; k < links.length; k += 3) {
        const [row, col, link] = links.subarray(k, k + 3);
        const address = colCache.n2l(col) + row;
        const place = (row * 16384) + col;
        if (place > last) last = place;
        else if (hyperlinkMap[address]) replace(hyperlinkMap[address], sheet.links[link]);
        hyperlinkMap[address] = sheet.links[link];
      }
      keptLinks = keepLinks(sheet, links, ignores('mergeCells') ? [] : merges, replace);
      if (replaced.size) sheet.notRead.push(['overlappingHyperlinks', replaced.size]);
    }
    const rows = [];
    if (!ignores('sheetData') && !isDialog) {
      const {dataTables} = more;
      rows.lazy = new Rows(cells, rowInfo, {styles, sharedStrings, date1904, hyperlinkMap, isMacro, dataTables});
    }
    const cols = columnsOf(sheet, styles);
    const model = {
      id: i + 1,
      name: sheet.name,
      state: STATES[sheet.state] || 'visible',
      cols: ignores('cols') || isDialog ? undefined : cols,
      rows,
      mergeCells: undefined,
      dataValidations: ignores('dataValidations') || isOther ? undefined : validationsOf(more.validations, date1904),
      properties: propertiesOf(sheet, styles),
      views: ignores('sheetViews') ? undefined : [viewOf(sheet)],
      pageSetup: pageSetupOf(sheet),
      headerFooter: headerFooterOf(sheet),
      hasFilter: sheet.hasFilter && !ignores('autoFilter') && !isDialog,
      media: [],
      sheetProtection: ignores('sheetProtection') ? null : protectionOf(sheet),
      tables: [],
      pivotTables: [],
      conditionalFormattings: [],
    };
    if (!ignores('conditionalFormatting') && !isOther) {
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
        const page = chart && chart.page && chartPageOf(chart.page);
        const read = chart && charts.part(chart, {draw: drawIn(file, chart), page});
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
        renamed: meta.renamed,
        connections: more.connections,
        links: meta.links,
        isDialog,
        isVml: isOther,
      });
      if (!ignores('drawing')) drawing.addAll(more.shapes);
      model.media = drawing.media;
      sheet.notRead.push(...drawing.notRead);
      if (lost && !ignores('drawing')) sheet.notRead.push(['charts', lost]);
      if (unknown) sheet.notRead.push(['chartParts', unknown]);
      if (near) sheet.notRead.push(['chartLooks', near]);
      const {elements, ...kept} = drawing.preserved || {};
      // those of a dialog or a sheet with macros are only in the VML, as in Excel 2007. It has all of them,
      // and nothing says for sure that such a sheet may have the other places
      if (isOther) delete kept.rels;
      if (kept.drawing || kept.vml) model.preserved = {sheetName: sheet.name, ...kept};
      if (elements && !isOther) model.preserved.elements = elements;
      // a file may have more than one shape with the same number
      const boxes = new Map(more.shapes.filter(({kind}) => kind === 25).map(shape => [shape.id, shape]));
      // the text is in the box, but for Excel 5.0 that has no boxes
      const known = more.notes.filter(note => note[5] !== undefined || boxes.has(note[3]));
      if (known.length < more.notes.length) sheet.notRead.push(['comments', more.notes.length - known.length]);
      if (!isDialog) {
        notes.set(file, known.map(note => [note[0], note[1], noteOf(note, boxes.get(note[3]), grid, styles)]));
      }
    }
    if (keptLinks.length) model.preserved = {sheetName: sheet.name, ...model.preserved, links: keptLinks};
    const header = headerOf(file);
    if (header) {
      const {elements = [], rels = [], ...known} = model.preserved || {};
      model.preserved = {
        sheetName: sheet.name,
        ...known,
        elements: [...elements, header.element],
        rels: [...rels, header.rel],
      };
    }
    if (background && !isDialog) model.media.push({type: 'background', imageId: images.add(background)});
    byIndex.set(sheet.index, model);
    return model;
  };
  const worksheets = sheets.map(modelOf);
  const otherModels = otherSheets.map(modelOf);

  const namesOf = readNames(meta, worksheets, byIndex, macros.length > 0);
  const {definedNames, others, unread: unreadNames, lost} = namesOf;
  if (meta.renamed) {
    // nobody looks into the code of the macros
    const called = macros.length ? meta.renamed.length : require('./renamed-names').calledInTexts(meta, strings, book);
    if (called) meta.notRead.push(['renamedNames', called]);
  }

  // the numbers that say how to calculate are in every sheet
  const preserved = {elements: workbookElements(meta, (sheets[0] || book[0]).meta)};
  if (meta.links.length) {
    const {parts, notRead} = linksOf(meta.links);
    preserved.externalLinks = parts;
    meta.notRead.push(...notRead);
  }
  const looks = new Looks(styles, meta.ownLooks);
  const dxfs = {dxfOf: bytes => looks.idOf(bytes), lookOf: (index, part) => looks.idOfOwn(index, part)};
  const tables = [];
  // what else has data from somewhere else
  let places;
  const ownPlaces = () => {
    places = places || lazy.Sources.placesOf(sheets.map(({meta: sheet}) => sheet), meta.renamed);
    return places;
  };
  const hasPivots = caches.length > 0 || sheets.some(({more}) => more.pivots.length);
  const hasQueries = hasPivots || meta.connections.length > 0 || sheets.some(({more}) => more.queries.length);
  const queries = hasQueries && new lazy.Queries.Queries(meta.connections);
  const pivots =
    hasPivots && new lazy.Pivots.Pivots(caches, ownPlaces(), {formats: meta.formats, queries, dxfOf: dxfs.dxfOf});
  const nameIn = hasQueries && nameFinder(definedNames, lazy.Queries.nameOf);
  if (theme === null) meta.notRead.push(['theme', 1]);
  else if (theme && theme.isPart) meta.notRead.push(['themePictures', 1]);
  if (theme && theme.rels.length) preserved.theme = {xml: theme.xml, rels: theme.rels};
  // the views that the user made
  const ownViews = !ignores('customSheetViews') && new Set(meta.views.map(([guid]) => guid));
  const nameOf = new Map();
  if (ownViews.size) {
    meta.names.forEach(([name, sheet, , , text]) => nameOf.set(`${sheet} ${name.toLowerCase()}`, text));
  }
  const filterRangeOf = ({index}) => guid => {
    const name = `Z_${guid.slice(1, -1).replace(/-/g, '_')}_.wvu.FilterData`.toLowerCase();
    const [range] = rangesOf(nameOf.get(`${index + 1} ${name}`) || '') || [];
    return range && plainRange(range);
  };
  // Excel changes all the sheets of a group at once
  const isInGroup = ({meta: {view: [flags] = []}}) => !!(flags & 0x200);
  const hasGroup = sheets.filter(isInGroup).length > 1;
  const keepElements = (worksheet, file) => {
    const {kind, meta: sheet, more, merges, links, cells, background, media, printer: device} = file;
    const {elements: own, lost: notRead} = sheetElements(
      {
        ...sheet,
        biff8: meta.biff8,
        gridColor: gridColorOf(sheet, meta.biff8, styles),
        isSelected: hasGroup && isInGroup({meta: sheet}),
      },
      more,
      worksheet.autoFilter,
      dxfs
    );
    sheet.notRead.push(...notRead);
    const {elements: known = []} = worksheet.preserved || {};
    const all = own.concat(known);
    if (kind === WORKSHEET && sheet.consolidation && !ignores('dataConsolidate')) {
      const {xml, rels, lost: gone, places: missing} = lazy.Sources.consolidationOf(
        sheet.consolidation,
        more.sources,
        ownPlaces(),
        !meta.biff8
      );
      all.push(xml);
      if (gone) sheet.notRead.push(['consolidation', gone]);
      if (missing) sheet.notRead.push(['externalPlaces', missing]);
      const {rels: before = []} = worksheet.preserved || {};
      if (rels.length) worksheet.preserved = {...worksheet.preserved, rels: [...before, ...rels]};
    }
    const elements = all.filter(xml => !(NOT_IN[kind] && NOT_IN[kind].test(xml)));
    if (NOT_IN[kind]) {
      const lists = [more.validations, more.conditions, more.features, more.scenarios, more.watches, more.tables];
      if (kind === DIALOG) lists.push(cells.types, more.notes, background ? [1] : []);
      const count = lists.reduce((sum, list) => sum + list.length, (merges.length / 4) + (links.length / 3));
      if (count) sheet.notRead.push([kind === DIALOG ? 'dialogSheetParts' : 'macroSheetParts', count]);
    }
    const phonetic = kind === WORKSHEET && sheet.phonetic && lazy.Phonetics.phoneticOf(sheet.phonetic, cells, styles);
    if (phonetic) {
      const {element: look, font: phoneticFont, cells: withPhonetics} = phonetic;
      elements.push(look);
      worksheet.preserved = {...worksheet.preserved, phoneticFont, cells: withPhonetics};
    }
    const printer = printerOf(device);
    if (printer) elements.push(element('pageSetup', {'xmlns:r': RELATIONSHIPS, 'r:id': printer.Id}));
    const views = viewsOf(more.views, {
      known: ownViews,
      page: viewPageOf({media}),
      filterRange: filterRangeOf(sheet),
      looks: dxfs,
    });
    if (views.element) elements.push(views.element);
    if (views.lost) sheet.notRead.push(['customViews', views.lost]);
    if (printer || views.rels.length) {
      const {rels = []} = worksheet.preserved || {};
      worksheet.preserved = {...worksheet.preserved, rels: rels.concat(printer || [], views.rels)};
    }
    if (elements.length) worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved, elements};
  };
  worksheets.forEach((worksheet, i) => {
    const {meta: sheet, more} = sheets[i];
    keepElements(worksheet, sheets[i]);
    if (more.tables.length && !ignores('tableParts')) {
      const read = tablesOf(more, {styles, ...dxfs});
      tables[i] = read.tables;
      if (read.lost) sheet.notRead.push(['tableParts', read.lost]);
      worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved};
    }
    if (more.queries.length) {
      const before = queries.lost;
      const sorts = more.sorts.filter(([flags]) => placeOf(flags) === IN_QUERY);
      const byId = new Map();
      (tables[i] || []).forEach(table => table.fields && byId.set(table.model.preserved.id, table));
      const rels = [];
      queries.add(worksheet.name, more.queries, sorts, nameIn(i)).forEach(query => {
        const table = byId.get(query.table);
        if (table && !table.query) {
          table.query = query;
          table.model.preserved.rels = [query.rel(table.fields)];
        } else rels.push(query.rel());
      });
      sheet.notRead.push(['queryParts', queries.lost - before]);
      const {rels: ownRels = []} = worksheet.preserved || {};
      worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved, rels: [...ownRels, ...rels]};
    }
    if (more.pivots.length) {
      const {rels, notRead: unread} = pivots.add(more.pivots);
      sheet.notRead.push(...unread);
      const {rels: before = []} = worksheet.preserved || {};
      if (rels.length)
        worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved, rels: [...before, ...rels]};
    }
    const alone = (tables[i] || []).filter(({fields, query}) => fields && !query).length;
    if (alone) sheet.notRead.push(['tableParts', alone]);
  });
  otherModels.forEach((worksheet, i) => keepElements(worksheet, otherSheets[i]));
  if (worksheets.some(worksheet => worksheet.preserved)) preserved.sheetNames = worksheets.map(({name}) => name);
  const isWithout = ({meta: sheet}) => sheet.notRead.some(([what, count]) => what === 'pivotTables' && count);
  if (hasPivots) {
    const {caches: pivotCaches, notRead: ofPivots} = pivots.finish(!sheets.some(isWithout));
    if (pivotCaches.length) preserved.pivotCaches = pivotCaches;
    meta.notRead.push(...ofPivots);
  }
  // the pivot tables have connections too
  if (hasQueries) {
    const before = queries.lost;
    const connections = queries.finish();
    if (connections) preserved.rels = [connections];
    meta.notRead.push(['connections', queries.gone], ['queryParts', queries.lost - before]);
  }
  const newStyles = newStylesOf(meta.newStyles);
  if (looks.list.length || newStyles) preserved.styles = {dxfs: looks.list, elements: newStyles ? [newStyles] : []};

  if (meta.phonetics.length) {
    const {texts, fonts, lost: damaged} = lazy.Phonetics.phoneticsOf(meta.phonetics, sharedStrings, styles);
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
    const setCodeName = file => (worksheet, i) => {
      const {codeName} = file[i].meta;
      if (codeName) worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved, codeName};
    };
    worksheets.forEach(setCodeName(sheets));
    otherModels.forEach(setCodeName(otherSheets));
  }

  // what a model has no place for
  const finish = (target, list) =>
    list.forEach((file, i) => {
      const {kind, meta: sheet, merges} = file;
      const worksheet = target.getWorksheet(i + 1);
      if (!ignores('mergeCells') && kind === WORKSHEET) mergeCells(worksheet, merges);
      if (kind === WORKSHEET && tables[i]) {
        const unread = addTables(worksheet, tables[i], !ignores('sheetData'));
        sheet.notRead.push(['tables', unread.tables.length], ['tableParts', unread.parts]);
        // the cells of a query are there without its table
        unread.tables.forEach(({query}) => query && worksheet._preserved.rels.push(query.rel()));
      }
      (notes.get(file) || []).forEach(([row, col, note]) => {
        if (col < 16384) worksheet.getCell(row + 1, col + 1).note = note;
      });
      if (sheet.rowBreaks && !ignores('rowBreaks') && kind !== DIALOG) {
        const breaks = [];
        for (let k = 0; k < sheet.rowBreaks.length; k += meta.biff8 ? 3 : 1) {
          breaks.push({id: sheet.rowBreaks[k], max: 16838, min: 0, man: 1});
        }
        worksheet.rowBreaks = breaks;
      }
    });

  const otherParts = new Map();
  if (otherSheets.length) {
    const names = otherModels.map(({name}) => name);
    otherModels.forEach(worksheet => (worksheet.preserved = {sheetName: worksheet.name, ...worksheet.preserved}));
    const model = {
      properties: {date1904},
      calcProperties: {},
      worksheets: otherModels,
      sheets: otherModels,
      definedNames: [],
      media: images.media,
      defaultFont: styles.defaultFont,
      isFile: true,
      preserved: {...preserved, elements: [], macros: undefined, codeName: undefined, sheetNames: names},
    };
    try {
      const parts = await partsOfOthers(model, {
        kinds: otherSheets.map(file => (file.kind === DIALOG ? 'dialog' : (file.meta.isIntl && 'intlMacros') || 'macros')),
        codeNames: otherModels.map(worksheet => worksheet.preserved.codeName),
        finish: target => finish(target, otherSheets),
      });
      otherSheets.forEach((file, i) => otherParts.set(file, parts[i]));
    } catch (error) {
      if (error instanceof Refusal || isLimit(error)) throw error;
      // the rest of the file is good
      const dialogs = otherSheets.filter(({kind}) => kind === DIALOG).length;
      if (dialogs) meta.notRead.push(['dialogSheets', dialogs]);
      if (dialogs < otherSheets.length) meta.notRead.push(['macroSheets', otherSheets.length - dialogs]);
    }
  }

  const {chartsheets, lost: lostSheets} = otherSheetsOf(book, {
    charts,
    styles,
    hasMacros: macros.length > 0,
    drawIn,
    otherParts,
    names: others,
    known: ownViews,
    headerOf,
  });
  if (chartsheets.length) {
    preserved.chartsheets = chartsheets;
    preserved.sheetNames = worksheets.map(({name}) => name);
  }
  // Excel repairs a file with a name of a sheet that is not there
  const present = book.filter(sheet => !lostSheets.has(sheet)).map(({meta: sheet}) => sheet);
  const hasSheet = new Set(present.map(({index}) => index));
  const names = new Set(present.map(({name}) => name.toLowerCase()));
  const isGone = text => DefinedNamesXform.sheetsOf(text).some(name => !names.has(name));
  const known = definedNames.filter(({ranges, formula = ''}) => ![formula, ...ranges].some(isGone));
  const noSheet = [...others].filter(([index]) => !hasSheet.has(index)).reduce((sum, [, own]) => sum + own.length, 0);
  const lostNames = lost + noSheet + (definedNames.length - known.length);
  if (lostNames) meta.notRead.push(['definedNames', lostNames]);
  // for the formulas of cells about them. See ../xlsx/keep/lost-formulas.js
  const {goneSheets = []} = meta;
  if (otherSheets.length || lostSheets.size || goneSheets.length) {
    const isKnown = new Set(known);
    preserved.goneSheets = [...goneSheets, ...[...lostSheets].map(({meta: {name}}) => name)];
    preserved.goneNames = [...unreadNames, ...definedNames.filter(name => !isKnown.has(name))]
      .map(({name, localSheetId}) => ({name, sheetName: (worksheets[localSheetId] || {}).name}));
    // what the formulas of the cells are about
    if (meta.usedSheets) preserved.used = {sheets: meta.usedSheets, names: meta.usedNames};
    preserved.sheetNames = worksheets.map(({name}) => name);
  }
  const lostCharts = [...lostSheets].filter(({kind}) => kind === CHART).length;
  if (lostCharts) meta.notRead.push(['chartSheets', lostCharts]);
  if (ownViews && ownViews.size) {
    // a view has a number for each sheet, and the workbook a list of them
    const indexes = new Map((meta.sheetIds || []).map((number, index) => [number, index]).reverse());
    const all = new Map(sheets.map(({meta: {index}}, i) => [index, worksheets[i]]));
    chartsheets.forEach(sheet => all.set(sheet.index, sheet));
    const [first] = all.values();
    const idOf = number => (all.get(indexes.get(number)) || first).id;
    if (first) preserved.elements.push(lazy.Views.workbookViews(meta.views, idOf));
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

  if (attached.length) {
    const {rels, lost: lostXml} = lazy.attachedOf(attached);
    if (rels.length) preserved.rels = [...(preserved.rels || []), ...rels];
    if (lostXml) meta.notRead.push(['attachedXml', lostXml]);
  }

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
    definedNames: known,
    views: view ? [view] : undefined,
    media: images.media,
    defaultFont: styles.defaultFont,
    fileStyles: styles.fileStyles,
    isFile: true,
  };
  if (theme) model.themes = {theme1: theme.xml};
  const workbookProtection = workbookProtectionOf(meta);
  if (workbookProtection) model.workbookProtection = workbookProtection;
  // the elements are always there, also if there are none
  if (Object.keys(preserved).length > 1 || preserved.elements.length) model.preserved = preserved;
  try {
    workbook.model = model;
  } catch (error) {
    // the names of the sheets: ExcelJS does not take an empty one, nor the same one twice
    throw new Error(`The .xls file cannot be read: ${error.message}`);
  }
  finish(workbook, sheets);
  if (preserved.pivotCaches) lazy.KeptPivots.fingerprint(workbook);
  const isAll = !found.part;
  // what the file lacks, if the user wants what is left of it
  const lackOf = ({name, incomplete}) => {
    if (isAll || !incomplete) return [];
    const {last: lastCell, ...rest} = incomplete;
    return [lazy.Incomplete.warningOf({...rest, lastCell, worksheet: name, part: `${found.part}/${name}`})];
  };
  const lacksMore = !isAll && (meta.lacksParts || !book.some(({meta: {incomplete}}) => incomplete));
  const warnings = [
    ...(lacksMore ? [lazy.Incomplete.bookWarningOf(found.part)] : []),
    ...warningsOf(meta.notRead),
    ...book.flatMap(({meta: sheet}) => [
      ...lackOf(sheet),
      ...renamedOf(sheet),
      ...warningsOf(sheet.notRead, sheet.name),
    ]),
  ];
  workbook.warnings = isAll ? warnings : lazy.Incomplete.shorten(warnings);
  return workbook;
};
