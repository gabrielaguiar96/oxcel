// From what the Rust engine reads in an .xls to the model of a workbook
/* eslint-disable no-bitwise, max-classes-per-file */
const Range = require('../doc/range');
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const Enums = require('../doc/enums');
const {LazyRows} = require('../xlsx/fast-read');
const {NUMBER, SHARED, FORMULA} = require('../engine/types');
const Styles = require('./styles');

const {ValueType} = Enums;

const STATES = ['visible', 'hidden', 'veryHidden'];
const PANES = ['bottomRight', 'topRight', 'bottomLeft', 'topLeft'];

// ExcelJS keeps an object for each cell with a name
const MAX_NAMED_CELLS = 2 ** 20;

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
      model.hyperlink = hyperlink;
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

const ALLOWED = ['formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'selectLockedCells', 'sort', 'autoFilter', 'pivotTables', 'selectUnlockedCells'];

const protectionOf = ({protect, protectObjects, protectScenarios, allow = []}) => {
  if (!isOn(protect)) return null;
  const protection = {sheet: true};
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
  // in characters, without the space around them: 5 of the 7 pixels of a character
  else if (isOn(meta.defaultWidth)) properties.defaultColWidth = meta.defaultWidth[0] + 0.71;
  const color = isOn(meta.tab) && styles.color(meta.tab[0]);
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
  charts: 'Charts are not read',
  chartSheets: 'Sheets that are only a chart are not read',
  macroSheets: 'Sheets with macros or dialogs of Excel 4.0 or 5.0 are not read',
  macros: 'Macros (VBA) are not read',
  images: 'Images are not read',
  shapes: 'Shapes, text boxes and form controls are not read',
  comments: 'Comments are not read',
  dataValidations: 'Data validations are not read',
  conditionalFormattings: 'Conditional formattings are not read',
  pivotTables: 'Pivot tables are not read. Their cells are there as values',
  tables: 'Tables are not read. Their cells are there',
  scenarios: 'Scenarios are not read',
  dataTables: 'What-if data tables are not read. Their cells have the last result',
  filterCriteria: 'The range of an autofilter is there, but not what it filters',
  columnBreaks: 'Page breaks between columns are not read',
  sheetPassword: 'The sheet is still protected, but without its password',
  workbookProtection: 'The protection of the workbook is not read',
  externalLinks: 'Links to other workbooks are not read',
  externalFormulas: 'Formulas that use another workbook are not read. Their cells have the last result',
  formulas: 'Some formulas are not known. Their cells have the last result',
  definedNames: 'Names of a constant, of a formula or of a very big range are not read, and of two with the same name only the first one',
  localNames: 'Names that belong to one worksheet are here names of the whole workbook',
  hyperlinks: 'Some hyperlinks are not read: the cell is empty or has a formula, or the link is not known',
  mergedCells: 'Some merged cells are not read, because they overlap others or are not valid',
};

const warningsOf = (notRead, worksheet) =>
  notRead.map(([feature, count]) => ({feature, ...(worksheet && {worksheet}), count, message: MESSAGES[feature]}));

// The names go to the workbook, and those with a meaning for Excel to the sheets
const readNames = (names, worksheets, byIndex) => {
  const definedNames = [];
  const known = new Set();
  let left = MAX_NAMED_CELLS;
  let lost = 0;
  let local = 0;
  names.forEach(([name, sheet, isBuiltIn, isHidden, text]) => {
    // LibreOffice writes them so if they are not $A$1:$F$20 but $A1:$F20, which is what ExcelJS puts
    // in an .xlsx
    const isXlsxName = name.startsWith('_xlnm.');
    if (isXlsxName) {
      name = name.slice(6);
      isBuiltIn = true;
      text = text && text.replace(/(\$[A-Z]+)(\d+)(?=:|,|$)/g, '$1$$$2');
    }
    const ranges = text ? rangesOf(text) : null;
    const worksheet = byIndex.get(sheet - 1);
    if (isBuiltIn) {
      if (name === 'Print_Area' && worksheet && ranges) {
        worksheet.pageSetup.printArea = ranges.map(plainRange).join('&&');
      } else if (name === 'Print_Titles' && worksheet && ranges) {
        ranges.forEach(range => {
          const {top, left: first, bottom, right} = new Range(range).model;
          if (first === 1 && right === 256) worksheet.pageSetup.printTitlesRow = `${top}:${bottom}`;
          else worksheet.pageSetup.printTitlesColumn = `${colCache.n2l(first)}:${colCache.n2l(right)}`;
        });
      } else if (name === '_FilterDatabase' && worksheet && ranges) {
        if (worksheet.hasFilter) worksheet.autoFilter = plainRange(ranges[0]);
      } else if (!isXlsxName && name !== '_FilterDatabase') {
        lost++;
      }
      return;
    }
    // ExcelJS has the names of a workbook only, and only of cells
    const key = name.toLowerCase();
    const count = (ranges || []).reduce((sum, range) => sum + new Range(range).count, 0);
    if (!ranges || known.has(key) || count > left) {
      // a function that is newer than the format has a hidden name
      if (!(isHidden && key.startsWith('_xlfn'))) lost++;
      return;
    }
    if (sheet) local++;
    known.add(key);
    left -= count;
    definedNames.push({name, ranges});
  });
  return {definedNames, lost, local};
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

module.exports = (workbook, {meta, strings, runs, sheets}, options) => {
  const {ignoreNodes = []} = options || {};
  const ignores = name => ignoreNodes.includes(name);
  const styles = new Styles(meta);
  const sharedStrings = new Strings(strings, runs, styles);
  const date1904 = !!meta.date1904;

  const byIndex = new Map();
  const worksheets = sheets.map(({meta: sheet, cells, rows: rowInfo, links}, i) => {
    const hyperlinkMap = {};
    if (!ignores('hyperlinks')) {
      for (let k = 0; k < links.length; k += 3) {
        const [row, col, link] = links.subarray(k, k + 3);
        hyperlinkMap[colCache.n2l(col) + row] = sheet.links[link];
      }
    }
    const rows = [];
    if (!ignores('sheetData')) rows.lazy = new Rows(cells, rowInfo, {styles, sharedStrings, date1904, hyperlinkMap});
    const model = {
      id: i + 1,
      name: sheet.name,
      state: STATES[sheet.state] || 'visible',
      cols: ignores('cols') ? undefined : columnsOf(sheet, styles),
      rows,
      mergeCells: undefined,
      dataValidations: undefined,
      properties: propertiesOf(sheet, styles),
      views: ignores('sheetViews') ? undefined : [viewOf(sheet)],
      pageSetup: pageSetupOf(sheet),
      headerFooter: sheet.header || sheet.footer ? {} : undefined,
      hasFilter: sheet.hasFilter && !ignores('autoFilter'),
      media: [],
      sheetProtection: ignores('sheetProtection') ? null : protectionOf(sheet),
      tables: [],
      pivotTables: [],
      conditionalFormattings: [],
    };
    if (sheet.header) model.headerFooter.oddHeader = sheet.header;
    if (sheet.footer) model.headerFooter.oddFooter = sheet.footer;
    byIndex.set(sheet.index, model);
    return model;
  });

  const {definedNames, lost, local} = readNames(meta.names, worksheets, byIndex);
  if (lost) meta.notRead.push(['definedNames', lost]);
  if (local) meta.notRead.push(['localNames', local]);

  // the first sheet of the window and the one in front, without the sheets that are not here
  const place = index => Math.max(0, sheets.findIndex(sheet => sheet.meta.index >= index));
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

  const {props} = meta;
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
    media: [],
    defaultFont: styles.font(0),
    isFile: true,
  };
  try {
    workbook.model = model;
  } catch (error) {
    // the names of the sheets: ExcelJS does not take an empty one, nor the same one twice
    throw new Error(`The .xls file cannot be read: ${error.message}`);
  }
  sheets.forEach(({meta: sheet, merges}, i) => {
    const worksheet = workbook.getWorksheet(i + 1);
    if (!ignores('mergeCells')) mergeCells(worksheet, merges);
    if (sheet.rowBreaks && !ignores('rowBreaks')) {
      worksheet.rowBreaks = sheet.rowBreaks.map(id => ({id, max: 16838, min: 0, man: 1}));
    }
  });
  workbook.warnings = sheets.reduce(
    (list, {meta: sheet}) => list.concat(warningsOf(sheet.notRead, sheet.name)),
    warningsOf(meta.notRead)
  );
  return workbook;
};
