// A sheet of an .xlsb, with cells, of macros, of a dialog or with a chart. MS-XLSB 2.1.7.62
const {eachRecord, BadRecord} = require('./records');
const {UnknownFormula, cellOf, errorOf, lettersOf, rangeOf} = require('./formula');
const {Filters, Rules, Validations, Sparklines, readRanges, readHeader, NEW} = require('./rules');
const {colorOf} = require('./styles');
const {richXml, phoneticXml} = require('./texts');
const {isoPassword, password} = require('./workbook');
const {element, encodeText, textElement, HEAD, MAIN, REL} = require('./xml');

const ROW = 0;
const BLANK = 1;
const RK = 2;
const ERROR = 3;
const BOOLEAN = 4;
const NUMBER = 5;
const STRING = 6;
const SHARED_STRING = 7;
const FORMULA_STRING = 8;
const FORMULA_NUMBER = 9;
const FORMULA_BOOLEAN = 10;
const FORMULA_ERROR = 11;
// the same as 1 to 7, for a cell that is next to the one before
const SHORT_BLANK = 12;
const SHORT_SHARED_STRING = 18;
const CELL_META = 49;
const VALUE_META = 50;
const RICH_STRING = 62;
const ARRAY_FORMULA = 426;
const SHARED_FORMULA = 427;
const DATA_TABLE = 428;

// the bytes that a cell must have
const SIZES = [12, 8, 12, 9, 9, 16, 12, 12, 12, 16, 9, 9];

const yes = value => (value ? 1 : undefined);
const no = value => (value ? undefined : 0);
const NONE = 0xffffffff;

// text of a big sheet that goes to bytes at once
const CHUNK = 1 << 16;

const PANES = [undefined, 'topRight', 'bottomLeft', 'topLeft'];
const VIEWS = [undefined, 'pageBreakPreview', 'pageLayout'];
const PRINT_ERRORS = [undefined, 'blank', 'dash', 'NA'];
const SHEET_STATES = [undefined, 'hidden', 'veryHidden'];
const FUNCTIONS = [
  'average',
  'count',
  'countNums',
  'max',
  'min',
  'product',
  'stdDev',
  'stdDevp',
  'sum',
  'var',
  'varp',
];
// what a protected sheet leaves to the user, in the order of the record. The first ones are free if nothing says so
const RIGHTS = [
  ['objects', true],
  ['scenarios', true],
  ['formatCells'],
  ['formatColumns'],
  ['formatRows'],
  ['insertColumns'],
  ['insertRows'],
  ['insertHyperlinks'],
  ['deleteColumns'],
  ['deleteRows'],
  ['selectLockedCells', true],
  ['sort'],
  ['autoFilter'],
  ['pivotTables'],
  ['selectUnlockedCells', true],
];
const IGNORED = [
  'evalError',
  'emptyCellReference',
  'numberStoredAsText',
  'formulaRange',
  'formula',
  'twoDigitTextYear',
  'unlockedFormula',
  'listDataValidation',
  'calculatedColumn',
];

const paneOf = number => (number === 0 ? 'bottomRight' : PANES[number]);
const twips = value => value / 20;

const rightsOf = fields => {
  const attributes = {sheet: yes(fields.u32())};
  RIGHTS.forEach(([name, isFree]) => {
    const mayDo = !!fields.u32();
    if (mayDo !== !!isFree) attributes[name] = mayDo ? 0 : 1;
  });
  return attributes;
};
const isoAttributes = (fields, spinCount) => {
  const {hash, salt, algorithm} = isoPassword(fields);
  return hash ? {algorithmName: algorithm, hashValue: hash, saltValue: salt, spinCount} : {};
};

// What a sheet and a custom view of it both have
class Page {
  constructor() {
    Object.assign(this, {selections: [], filters: undefined, parts: {}});
  }

  take(type, fields) {
    const {parts} = this;
    switch (type) {
      case 151: {
        const [xSplit, ySplit] = [fields.f64(), fields.f64()];
        const topLeftCell = cellOf(fields.u32(), fields.u32());
        const activePane = paneOf(fields.u32());
        const flags = fields.u8();
        let state;
        if (flags & 1) state = flags & 2 ? 'frozen' : 'frozenSplit';
        this.pane = element('pane', {
          xSplit: xSplit || undefined,
          ySplit: ySplit || undefined,
          topLeftCell,
          activePane: activePane === 'topLeft' ? undefined : activePane,
          state,
        });
        break;
      }
      case 152: {
        const pane = paneOf(fields.u32());
        const activeCell = cellOf(fields.u32(), fields.u32());
        const activeCellId = fields.u32();
        const {ref} = readRanges(fields);
        // the same as none
        if (pane === 'topLeft' && activeCell === 'A1' && ref === 'A1') break;
        this.selections.push(
          element('selection', {
            pane: pane === 'topLeft' ? undefined : pane,
            activeCell,
            activeCellId: activeCellId || undefined,
            sqref: ref,
          })
        );
        break;
      }
      case 476: {
        const [left, right, top, bottom, header, footer] = [0, 0, 0, 0, 0, 0].map(() =>
          fields.f64()
        );
        parts.margins = element('pageMargins', {
          left,
          right,
          top,
          bottom,
          header,
          footer,
        });
        break;
      }
      case 477: {
        const flags = fields.u16();
        // a sheet that says nothing has it too
        if (flags & 15) {
          parts.print = element('printOptions', {
            horizontalCentered: yes(flags & 1),
            verticalCentered: yes(flags & 2),
            headings: yes(flags & 4),
            gridLines: yes(flags & 8),
          });
        }
        break;
      }
      case 478:
        parts.setup = setupXml(fields);
        break;
      case 479: {
        const flags = fields.u16();
        const tags = [
          'oddHeader',
          'oddFooter',
          'evenHeader',
          'evenFooter',
          'firstHeader',
          'firstFooter',
        ];
        const texts = tags.map(tag => {
          const text = fields.left >= 4 ? fields.textOrNone() : undefined;
          return text && textElement(tag, text);
        });
        const attributes = {
          differentOddEven: yes(flags & 1),
          differentFirst: yes(flags & 2),
          scaleWithDoc: no(flags & 4),
          alignWithMargins: no(flags & 8),
        };
        // most sheets have one that says nothing
        if (texts.some(Boolean) || flags !== 0xc)
          parts.header = element('headerFooter', attributes, texts);
        break;
      }
      case 392:
      case 394:
        this.breaks = {
          tag: type === 392 ? 'rowBreaks' : 'colBreaks',
          list: [],
          manual: 0,
        };
        break;
      case 396: {
        const [id, min, max, man, pt] = [
          fields.u32(),
          fields.u32(),
          fields.u32(),
          fields.u32(),
          fields.u32(),
        ];
        if (!this.breaks) break;
        if (man) this.breaks.manual++;
        this.breaks.list.push(
          element('brk', {
            id,
            min: min || undefined,
            max,
            man: yes(man),
            pt: yes(pt),
          })
        );
        break;
      }
      case 393:
      case 395: {
        const {tag, list, manual} = this.breaks || {list: []};
        if (list.length)
          parts[tag] = element(tag, {count: list.length, manualBreakCount: manual}, list);
        this.breaks = undefined;
        break;
      }
      case 161:
        this.filters = new Filters();
        return this.filters.take(type, fields);
      case 530:
        // the order of a sheet without a filter
        if (!this.filters) this.filters = new Filters();
        return this.filters.take(type, fields);
      default:
        return this.filters ? this.filters.take(type, fields) : false;
    }
    return true;
  }
}

const setupXml = fields => {
  const [paperSize, scale, horizontalDpi, verticalDpi] = [
    fields.u32(),
    fields.u32(),
    fields.u32(),
    fields.u32(),
  ];
  const [copies, firstPage, fitToWidth, fitToHeight] = [
    fields.u32(),
    fields.i32(),
    fields.u32(),
    fields.u32(),
  ];
  const flags = fields.u16();
  const relId = fields.left >= 4 ? fields.textOrNone() : undefined;
  let cellComments;
  if (flags & 0x20) cellComments = flags & 0x100 ? 'atEnd' : 'asDisplayed';
  let orientation;
  if (!(flags & 0x40)) orientation = flags & 2 ? 'landscape' : 'portrait';
  return element('pageSetup', {
    // 0 is not known
    paperSize: paperSize || undefined,
    scale: scale && scale !== 100 ? scale : undefined,
    firstPageNumber: flags & 0x80 ? firstPage : undefined,
    fitToWidth: fitToWidth === 1 ? undefined : fitToWidth,
    fitToHeight: fitToHeight === 1 ? undefined : fitToHeight,
    pageOrder: flags & 1 ? 'overThenDown' : undefined,
    orientation,
    blackAndWhite: yes(flags & 8),
    draft: yes(flags & 0x10),
    cellComments,
    useFirstPageNumber: yes(flags & 0x80),
    errors: PRINT_ERRORS[(flags >> 9) & 3],
    horizontalDpi: horizontalDpi || undefined,
    verticalDpi: verticalDpi || undefined,
    copies: copies > 1 ? copies : undefined,
    'r:id': relId || undefined,
  });
};

const chartSetupXml = fields => {
  const [paperSize, horizontalDpi, verticalDpi, copies] = [
    fields.u32(),
    fields.u32(),
    fields.u32(),
    fields.u32(),
  ];
  const firstPageNumber = fields.u16();
  const flags = fields.u16();
  const relId = fields.left >= 4 ? fields.textOrNone() : undefined;
  let orientation;
  if (!(flags & 8)) orientation = flags & 1 ? 'landscape' : 'portrait';
  return element('pageSetup', {
    paperSize: paperSize || undefined,
    firstPageNumber: flags & 0x10 ? firstPageNumber : undefined,
    orientation,
    blackAndWhite: yes(flags & 4),
    draft: yes(flags & 0x20),
    useFirstPageNumber: yes(flags & 0x10),
    horizontalDpi: horizontalDpi || undefined,
    verticalDpi: verticalDpi || undefined,
    copies: copies > 1 ? copies : undefined,
    'r:id': relId || undefined,
  });
};

// The rows, as text. A formula that more than one cell has comes after the first of them
class Cells {
  constructor({formulas, fonts, onLost}, defaultHeight) {
    Object.assign(this, {formulas, fonts, onLost, defaultHeight});
    this.chunks = [];
    this.text = '';
    this.runXmls = [];
    // the number of a shared formula by its first cell
    this.shared = new Map();
    this.row = -1;
    this.col = -1;
    this.hasRow = false;
    this.pending = undefined;
    this.meta = '';
  }

  startRow(fields) {
    this.endRow();
    const row = fields.u32();
    this.row = row;
    this.col = -1;
    this.hasRow = true;
    const style = fields.u32();
    const height = fields.u16();
    const [thick, flags] = [fields.u8(), fields.u8()];
    const more = fields.left ? fields.u8() : 0;
    let text = `<row r="${row + 1}"`;
    if (flags & 0x40) text += ` s="${style}" customFormat="1"`;
    if (flags & 0x20 || height !== this.defaultHeight) text += ` ht="${twips(height)}"`;
    if (flags & 0x10) text += ' hidden="1"';
    if (flags & 0x20) text += ' customHeight="1"';
    if (flags & 7) text += ` outlineLevel="${flags & 7}"`;
    if (flags & 8) text += ' collapsed="1"';
    if (thick & 1) text += ' thickTop="1"';
    if (thick & 2) text += ' thickBot="1"';
    if (more & 1) text += ' ph="1"';
    this.text += `${text}>`;
  }

  endRow() {
    if (this.pending) this.flush();
    if (!this.hasRow) return;
    this.hasRow = false;
    this.text += '</row>';
    if (this.text.length > CHUNK) {
      this.chunks.push(Buffer.from(this.text));
      this.text = '';
    }
  }

  // the start of <c>, without its type
  start(fields, isShort) {
    if (this.pending) this.flush();
    this.col = isShort ? this.col + 1 : fields.u32();
    const style = fields.u32();
    let text = `<c r="${lettersOf(this.col)}${this.row + 1}"`;
    if (style & 0xffffff) text += ` s="${style & 0xffffff}"`;
    if (this.meta) {
      text += this.meta;
      this.meta = '';
    }
    return style & 0x1000000 ? `${text} ph="1"` : text;
  }

  take(type, fields) {
    if (type === ROW) {
      this.startRow(fields);
      return true;
    }
    if (type > RICH_STRING && (type < ARRAY_FORMULA || type > DATA_TABLE)) return false;
    let kind = type;
    const isShort = type >= SHORT_BLANK && type <= SHORT_SHARED_STRING;
    if (isShort) kind -= SHORT_BLANK - BLANK;
    // the last fields of other records may be missing, but a cell without its value is another one
    if (fields.left < (SIZES[kind] || 0) - (isShort ? 4 : 0)) throw new BadRecord('a cell is cut');
    switch (kind) {
      case BLANK:
        this.text += `${this.start(fields, isShort)}/>`;
        break;
      case RK: {
        const start = this.start(fields, isShort);
        this.text += `${start}><v>${this.rk(fields)}</v></c>`;
        break;
      }
      case NUMBER: {
        const start = this.start(fields, isShort);
        this.text += `${start}><v>${numberText(fields.f64())}</v></c>`;
        break;
      }
      case SHARED_STRING: {
        const start = this.start(fields, isShort);
        this.text += `${start} t="s"><v>${fields.u32()}</v></c>`;
        break;
      }
      case STRING: {
        const start = this.start(fields, isShort);
        this.text += `${start} t="inlineStr"><is>${textElement('t', fields.text())}</is></c>`;
        break;
      }
      case RICH_STRING: {
        const start = this.start(fields);
        this.text += `${start} t="inlineStr"><is>${richXml(
          fields,
          this.fonts,
          this.runXmls
        )}</is></c>`;
        break;
      }
      case BOOLEAN: {
        const start = this.start(fields, isShort);
        this.text += `${start} t="b"><v>${fields.u8() ? 1 : 0}</v></c>`;
        break;
      }
      case ERROR: {
        const start = this.start(fields, isShort);
        this.text += `${start} t="e"><v>${errorOf(fields.u8())}</v></c>`;
        break;
      }
      case FORMULA_NUMBER: {
        const start = this.start(fields);
        this.formula(fields, `${start}>`, `<v>${numberText(fields.f64())}</v>`);
        break;
      }
      case FORMULA_STRING: {
        const start = this.start(fields);
        const text = fields.text();
        this.formula(fields, `${start} t="str">`, text ? textElement('v', text) : '<v></v>');
        break;
      }
      case FORMULA_BOOLEAN: {
        const start = this.start(fields);
        this.formula(fields, `${start} t="b">`, `<v>${fields.u8() ? 1 : 0}</v>`);
        break;
      }
      case FORMULA_ERROR: {
        const start = this.start(fields);
        this.formula(fields, `${start} t="e">`, `<v>${errorOf(fields.u8())}</v>`);
        break;
      }
      case CELL_META:
        if (this.pending) this.flush();
        this.meta += ` cm="${fields.u32()}"`;
        break;
      case VALUE_META:
        if (this.pending) this.flush();
        this.meta += ` vm="${fields.u32()}"`;
        break;
      case ARRAY_FORMULA:
      case SHARED_FORMULA:
        this.groupFormula(kind, fields);
        break;
      case DATA_TABLE:
        this.dataTable(fields);
        break;
      default:
        return false;
    }
    return true;
  }

  // MS-XLSB 2.5.123
  rk(fields) {
    const from = fields.take(4);
    const value = fields.view.getInt32(from, true);
    let number;
    if (value & 2) {
      number = value >> 2;
    } else {
      WORD.setInt32(4, value & ~3, true);
      number = WORD.getFloat64(0, true);
    }
    return value & 1 ? number / 100 : number;
  }

  formula(fields, start, value) {
    const flags = fields.u16();
    const always = flags & 2 ? ' ca="1"' : '';
    const from = fields.at;
    const size = fields.left >= 4 ? fields.u32() : 0;
    if (size && fields.left && fields.bytes[fields.at] === 1) {
      // the formula is of another cell, or comes with the next record. MS-XLSB 2.5.98.29
      fields.u8();
      const row = fields.u32();
      const key = `${row},${
        fields.left >= 8 && fields.view.getUint32(fields.at, true) >= 4
          ? (fields.u32(), fields.u32())
          : ''
      }`;
      const number = this.shared.get(key);
      if (number !== undefined)
        this.text += `${start}<f${always} t="shared" si="${number}"/>${value}</c>`;
      else
        this.pending = {
          start,
          value,
          key,
          always,
          row: this.row,
          col: this.col,
        };
      return;
    }
    fields.at = from;
    const text = size
      ? this.textOf(() => this.formulas.read(fields, [this.row, this.col]))
      : undefined;
    this.text += `${start}${
      text === undefined ? '' : `<f${always}>${encodeText(text)}</f>`
    }${value}</c>`;
  }

  textOf(read) {
    try {
      return read();
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      this.onLost('formulas');
      return undefined;
    }
  }

  // A cell that is waiting for its formula has none, for it is of an array or a table that began before, or it is lost
  flush(formula = '') {
    const {start, value} = this.pending;
    this.pending = undefined;
    this.text += `${start}${formula}${value}</c>`;
  }

  // The cells of a data table have their values only: the first of them is already in the text
  dataTable(fields) {
    if (this.pending) this.flush();
    const at = this.text.lastIndexOf('<c ');
    if (at === -1 || !this.hasRow) return;
    const ref = rangeOf(fields.range());
    const [row1, col1, row2, col2] = [fields.u32(), fields.u32(), fields.u32(), fields.u32()];
    const flags = fields.u8();
    const attributes = [
      `t="dataTable" ref="${ref}" dt2D="${flags & 2 ? 1 : 0}" dtr="${flags & 1}"`,
      flags & 4 ? 'del1="1"' : `r1="${cellOf(row1, col1)}"`,
    ];
    if (flags & 2) attributes.push(flags & 8 ? 'del2="1"' : `r2="${cellOf(row2, col2)}"`);
    if (flags & 16) attributes.push('ca="1"');
    const formula = `<f ${attributes.join(' ')}/>`;
    const cell = this.text
      .slice(at)
      .replace(/\/>$/, '></c>')
      .replace(/ t="inlineStr"><is><t([^>]*)>([^<]*)<\/t><\/is>/, ' t="str"><v$1>$2</v>')
      .replace('>', () => `>${formula}`);
    this.text = this.text.slice(0, at) + cell;
  }

  groupFormula(type, fields) {
    if (!this.pending) return;
    const {key, always, row, col} = this.pending;
    const range = fields.range();
    const ref = rangeOf(range);
    let isAlways = always;
    if (type === ARRAY_FORMULA && fields.u8() & 1) isAlways = ' ca="1"';
    const text = this.textOf(() => this.formulas.read(fields, [row, col]));
    if (text === undefined) {
      this.flush();
    } else if (type === ARRAY_FORMULA) {
      this.flush(`<f t="array" ref="${ref}"${isAlways}>${encodeText(text)}</f>`);
    } else {
      const number = this.shared.size;
      this.shared.set(key, number);
      this.flush(`<f${isAlways} t="shared" ref="${ref}" si="${number}">${encodeText(text)}</f>`);
    }
  }

  end() {
    this.endRow();
    this.chunks.push(Buffer.from(this.text));
    this.text = '';
    return this.chunks;
  }
}

const WORD = new DataView(new ArrayBuffer(8));
const numberText = value => (Number.isFinite(value) ? value : 0);

// What a sheet can have that this does not read, by its record: {number: the key of its warning}
const UNREAD = {
  556: 'webPublishing',
  1083: 'slicers',
  1081: 'slicers',
  2089: 'slicers',
  2070: 'webExtensions',
  590: 'smartTags',
  1177: 'filters',
  1178: 'filters',
  1181: 'filters',
  1152: 'filters',
  5081: 'filters',
  5086: 'filters',
  5089: 'filters',
  5090: 'filters',
  5092: 'filters',
};

/* The XML of a sheet as a list of Buffers.
   `kind` is worksheet, macrosheet, dialogsheet or chartsheet
   `context` is {formulas, fonts, looks, onLost}, where `onLost(key)` says that something is not there */
const readSheet = (bytes, kind, context) => {
  const {formulas, onLost} = context;
  const page = new Page();
  const views = [];
  const customViews = [];
  const parts = {};
  const lists = {};
  const add = (name, item) => (lists[name] = lists[name] || []).push(item);
  const rules = new Rules(formulas, context.looks, onLost);
  const validations = new Validations(formulas, onLost);
  const sparklines = new Sparklines(formulas, onLost);
  let defaultHeight = 300;
  let cells;
  let chunks = [];
  let isInCells = false;
  let place = page;
  let iso;
  let scenario;
  const newRanges = [];

  const tryRead = (key, read) => {
    try {
      return read();
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      onLost(key);
      return undefined;
    }
  };

  const readRange = (fields, isNew) => {
    let refs;
    if (isNew)
      refs = readHeader(fields, formulas)
        .ranges.map(({ref}) => ref)
        .join(' ');
    return own => {
      const attributes = own();
      if (!isNew) refs = readRanges(fields).ref;
      const name = fields.text();
      fields.slice(fields.u32());
      return {attributes, name, sqref: refs};
    };
  };

  const other = (type, fields) => {
    switch (type) {
      case 145:
        cells = new Cells(context, defaultHeight);
        isInCells = true;
        break;
      case 147: {
        const flags = fields.u16() | (fields.u8() << 16);
        const color = colorOf(fields);
        const [row, col] = [fields.u32(), fields.u32()];
        const codeName = fields.left >= 4 ? fields.text() : '';
        const bit = at => (flags >> at) & 1;
        const outline = {
          applyStyles: yes(bit(5)),
          summaryBelow: no(bit(6)),
          summaryRight: no(bit(7)),
          showOutlineSymbols: no(bit(10)),
        };
        const setup = {autoPageBreaks: no(bit(0)), fitToPage: yes(bit(8))};
        const isSet = attributes => Object.values(attributes).some(value => value !== undefined);
        parts.properties = element(
          'sheetPr',
          {
            syncHorizontal: yes(bit(12)),
            syncVertical: yes(bit(13)),
            syncRef: row !== NONE && col !== NONE ? cellOf(row, col) : undefined,
            transitionEvaluation: yes(bit(14)),
            transitionEntry: yes(bit(15)),
            published: no(bit(3)),
            codeName: codeName || undefined,
            filterMode: yes(bit(16)),
            enableFormatConditionsCalculation: no(bit(17)),
          },
          color && !color.auto && element('tabColor', color),
          isSet(outline) && element('outlinePr', outline),
          isSet(setup) && element('pageSetUpPr', setup)
        );
        break;
      }
      case 651: {
        const published = no(fields.u16() & 1);
        const color = colorOf(fields);
        const codeName = fields.left >= 4 ? fields.text() : '';
        parts.properties = element(
          'sheetPr',
          {published, codeName: codeName || undefined},
          color && !color.auto && element('tabColor', color)
        );
        break;
      }
      case 148:
        parts.dimension = element('dimension', {
          ref: rangeOf(fields.range()),
        });
        break;
      case 137:
        views.push({attributes: viewOf(fields)});
        place = new Page();
        break;
      case 138: {
        const view = views[views.length - 1];
        if (view) view.inside = [place.pane, place.selections];
        place = page;
        break;
      }
      case 141: {
        const flags = fields.u16();
        const [scale, workbookViewId] = [fields.u32(), fields.u32()];
        views.push({
          attributes: {
            tabSelected: yes(flags & 1),
            zoomScale: scale && scale !== 100 ? scale : undefined,
            workbookViewId,
          },
        });
        break;
      }
      case 485: {
        const [width, count, height] = [fields.u32(), fields.u16(), fields.u16()];
        const [flags, rows, cols] = [fields.u16(), fields.u8(), fields.u8()];
        defaultHeight = height;
        parts.format = element('sheetFormatPr', {
          baseColWidth: count === 8 ? undefined : count,
          defaultColWidth: width === NONE ? undefined : width / 256,
          defaultRowHeight: twips(height),
          customHeight: yes(flags & 1),
          zeroHeight: yes(flags & 2),
          thickTop: yes(flags & 4),
          thickBottom: yes(flags & 8),
          outlineLevelRow: rows || undefined,
          outlineLevelCol: cols || undefined,
        });
        break;
      }
      case 60: {
        const [min, max, width, style] = [fields.u32(), fields.u32(), fields.u32(), fields.u32()];
        const flags = fields.u16();
        add(
          'cols',
          element('col', {
            min: min + 1,
            max: max + 1,
            width: width / 256,
            style: style || undefined,
            hidden: yes(flags & 1),
            bestFit: yes(flags & 4),
            customWidth: yes(flags & 2),
            phonetic: yes(flags & 8),
            outlineLevel: (flags >> 8) & 7 || undefined,
            collapsed: yes(flags & 0x1000),
          })
        );
        break;
      }
      case 663:
        parts.calculation = element('sheetCalcPr', {
          fullCalcOnLoad: yes(fields.u8()),
        });
        break;
      // the one with a better password comes first
      case 678: {
        const spinCount = fields.u32();
        const rights = rightsOf(fields);
        iso = {...isoAttributes(fields, spinCount), ...rights};
        break;
      }
      case 535: {
        const hash = fields.u16();
        const rights = {password: password(hash), ...rightsOf(fields)};
        const attributes = iso || rights;
        iso = undefined;
        if (attributes.sheet || attributes.password || attributes.hashValue) {
          parts.protection = element('sheetProtection', attributes);
        }
        break;
      }
      case 679: {
        const spinCount = fields.u32();
        const rights = {
          content: yes(fields.u32()),
          objects: yes(fields.u32()),
        };
        iso = {...isoAttributes(fields, spinCount), ...rights};
        break;
      }
      case 669: {
        const hash = fields.u16();
        const rights = {
          password: password(hash),
          content: yes(fields.u32()),
          objects: yes(fields.u32()),
        };
        if (iso || rights.content || rights.objects || hash)
          parts.protection = element('sheetProtection', iso || rights);
        iso = undefined;
        break;
      }
      case 680:
      case 1104: {
        const spinCount = {};
        const {name, sqref} = readRange(fields, type === 1104)(() => (spinCount.is = fields.u32()));
        iso = {...isoAttributes(fields, spinCount.is), name, sqref};
        break;
      }
      case 536:
      case 1103: {
        const {
          attributes: hash,
          name,
          sqref,
        } = readRange(fields, type === 1103)(() => fields.u16());
        const attributes = iso || {password: password(hash), name, sqref};
        iso = undefined;
        if (type === 536) {
          add('ranges', element('protectedRange', attributes));
        } else {
          const {sqref: place14, ...rest} = attributes;
          newRanges.push(element('x14:protectedRange', rest, `<xm:sqref>${place14}</xm:sqref>`));
        }
        break;
      }
      case 500: {
        const [current, show] = [fields.u16(), fields.u16()];
        parts.scenarios = {
          current,
          show,
          sqref: readRanges(fields).ref || undefined,
        };
        break;
      }
      case 502: {
        fields.u16();
        const [locked, hidden] = [yes(fields.u32()), yes(fields.u32())];
        const [name, comment, user] = [fields.text(), fields.text(), fields.text()];
        scenario = {
          name,
          locked,
          hidden,
          user: user || undefined,
          comment: comment || undefined,
          inside: [],
        };
        break;
      }
      case 504: {
        const r = cellOf(fields.u32(), fields.u32());
        fields.take(8);
        const numFmtId = fields.u16() || undefined;
        if (scenario)
          scenario.inside.push(element('inputCells', {r, val: fields.text(), numFmtId}));
        break;
      }
      case 503:
        if (scenario) {
          const {inside, ...attributes} = scenario;
          add('scenarios', element('scenario', {...attributes, count: inside.length}, inside));
          scenario = undefined;
        }
        break;
      case 495: {
        const name = FUNCTIONS[fields.u8()];
        const flags = fields.u8();
        parts.consolidation = {
          function: name === 'sum' ? undefined : name,
          leftLabels: yes(flags & 1),
          topLabels: yes(flags & 2),
          link: yes(flags & 4),
        };
        break;
      }
      case 499: {
        const [isName, isBuiltIn] = [fields.u8(), fields.u8()];
        const ref = rangeOf(fields.range());
        const [name, sheet, relId] = [
          fields.text(),
          fields.text(),
          fields.left >= 4 ? fields.textOrNone() : undefined,
        ];
        add(
          'sources',
          element('dataRef', {
            ref: isName ? undefined : ref,
            name: isName
              ? `${isBuiltIn && !name.startsWith('_xlnm.') ? '_xlnm.' : ''}${name}`
              : undefined,
            sheet: sheet || undefined,
            'r:id': relId || undefined,
          })
        );
        break;
      }
      case 423:
        place = new Page();
        place.attributes = customViewOf(fields);
        break;
      case 424: {
        const {attributes, pane, selections, filters, parts: own} = place;
        if (attributes) {
          customViews.push(
            element(
              'customSheetView',
              attributes,
              pane,
              selections,
              own.rowBreaks,
              own.colBreaks,
              own.margins,
              own.print,
              own.setup,
              own.header,
              filters && filters.toXml().filter
            )
          );
        }
        place = page;
        break;
      }
      case 655: {
        const [guid, , scale, state] = [fields.guid(), fields.u32(), fields.u32(), fields.u32()];
        place = new Page();
        place.attributes = {
          guid,
          scale: scale === 100 ? undefined : scale,
          state: SHEET_STATES[state & 3],
        };
        break;
      }
      case 656: {
        const {attributes, parts: own} = place;
        if (attributes) {
          customViews.push(
            element('customSheetView', attributes, own.margins, own.setup, own.header)
          );
        }
        place = page;
        break;
      }
      case 652:
        place.parts.setup = chartSetupXml(fields);
        break;
      case 176:
        add('merges', element('mergeCell', {ref: rangeOf(fields.range())}));
        break;
      case 537:
        parts.phonetics = phoneticXml({
          fontId: fields.u16(),
          type: fields.u32(),
          alignment: fields.u32(),
        });
        break;
      case 494: {
        const ref = rangeOf(fields.range());
        const [relId, location, tooltip, display] = [
          fields.textOrNone(),
          ...[0, 0, 0].map(() => (fields.left >= 4 ? fields.text() : '')),
        ];
        add(
          'links',
          element('hyperlink', {
            ref,
            'r:id': relId || undefined,
            location: location || undefined,
            tooltip: tooltip || undefined,
            display: display || undefined,
          })
        );
        break;
      }
      case 625:
        add('customs', element('customPr', {name: fields.text(), 'r:id': fields.text()}));
        break;
      case 607:
        add('watches', element('cellWatch', {r: cellOf(fields.u32(), fields.u32())}));
        break;
      case 649: {
        const flags = fields.u32();
        const attributes = {sqref: readRanges(fields).ref};
        IGNORED.forEach((name, i) => (attributes[name] = yes((flags >> i) & 1)));
        add('ignored', element('ignoredError', attributes));
        break;
      }
      case 1105: {
        const [{ref}] = readHeader(fields, formulas).ranges;
        const flags = fields.u32();
        const attributes = {};
        IGNORED.forEach((name, i) => (attributes[name] = yes((flags >> i) & 1)));
        add('newIgnored', element('x14:ignoredError', attributes, `<xm:sqref>${ref}</xm:sqref>`));
        break;
      }
      case 550:
        parts.drawing = element('drawing', {'r:id': fields.text()});
        break;
      case 551:
        parts.legacy = element('legacyDrawing', {'r:id': fields.text()});
        break;
      case 552:
        parts.legacyHeader = element('legacyDrawingHF', {
          'r:id': fields.text(),
        });
        break;
      case 562:
        parts.picture = element('picture', {'r:id': fields.text()});
        break;
      case 639: {
        const [aspect, update, shapeId] = [fields.u32(), fields.u32(), fields.u32()];
        const flags = fields.u16();
        const progId = fields.text();
        const link =
          flags & 1 ? tryRead('formulas', () => formulas.read(fields, [0, 0], true)) : undefined;
        const relId = fields.left >= 4 ? fields.textOrNone() : undefined;
        add(
          'objects',
          element('oleObject', {
            progId: progId || undefined,
            dvAspect: aspect === 4 ? 'DVASPECT_ICON' : undefined,
            link,
            oleUpdate: [undefined, 'OLEUPDATE_ALWAYS', undefined, 'OLEUPDATE_ONCALL'][update],
            autoLoad: yes(flags & 2),
            shapeId,
            'r:id': relId || undefined,
          })
        );
        break;
      }
      case 644:
        add(
          'controls',
          element('control', {
            shapeId: fields.u32(),
            'r:id': fields.text(),
            name: fields.left >= 4 ? fields.text() : undefined,
          })
        );
        break;
      case 661:
        add('tables', element('tablePart', {'r:id': fields.text()}));
        break;
      default:
        if (UNREAD[type]) onLost(UNREAD[type]);
    }
  };

  eachRecord(bytes, (type, fields) => {
    if (isInCells) {
      if (cells.take(type, fields)) return;
      if (type === 146) {
        chunks = cells.end();
        isInCells = false;
      }
      return;
    }
    if (place.take(type, fields) || rules.take(type, fields) || validations.take(type, fields))
      return;
    if (sparklines.take(type, fields)) return;
    other(type, fields);
  });
  if (isInCells) chunks = cells.end();

  const list = (tag, items, hasCount) =>
    items && element(tag, hasCount ? {count: items.length} : undefined, items);
  const viewXml = tag =>
    views.length > 0 &&
    element(
      'sheetViews',
      undefined,
      views.map(({attributes, inside}) => element(tag, attributes, inside))
    );
  const viewsXml = customViews.length > 0 && element('customSheetViews', undefined, customViews);
  const own = page.parts;
  const {drawing, legacy, legacyHeader, picture} = parts;
  if (kind === 'chartsheet') {
    const setup = [own.margins, own.setup, own.header];
    const content = [
      parts.properties,
      viewXml('sheetView'),
      parts.protection,
      viewsXml,
      setup,
      drawing,
      legacy,
      legacyHeader,
      picture,
    ];
    return [Buffer.from(HEAD + element('chartsheet', {xmlns: MAIN, 'xmlns:r': REL}, content))];
  }

  const {filter, sort} = page.filters ? page.filters.toXml() : {};
  const formats = rules.toXml();
  const checks = validations.toXml();
  const ext = [
    formats.ext,
    checks.ext,
    newRanges.length > 0 &&
      `<ext uri="{FC87AEE6-9EDD-4A0A-B7FB-166176984837}" xmlns:x14="${NEW}">${element(
        'x14:protectedRanges',
        {'xmlns:xm': CELLS},
        newRanges
      )}</ext>`,
    lists.newIgnored &&
      `<ext uri="{01252117-D84E-4E92-8308-4BE1C098FCBB}" xmlns:x14="${NEW}">${element(
        'x14:ignoredErrors',
        {'xmlns:xm': CELLS},
        lists.newIgnored
      )}</ext>`,
    sparklines.toXml(),
  ].filter(Boolean);
  const {inside: scenarios = lists.scenarios, ...scenarioAttributes} = parts.scenarios || {};
  const before = [
    parts.properties,
    parts.dimension,
    viewXml('sheetView'),
    parts.format || element('sheetFormatPr', {defaultRowHeight: 15}),
    list('cols', lists.cols),
  ];
  const after = [
    parts.calculation,
    parts.protection,
    list('protectedRanges', lists.ranges),
    scenarios && element('scenarios', scenarioAttributes, scenarios),
    filter,
    sort,
    parts.consolidation &&
      element(
        'dataConsolidate',
        parts.consolidation,
        lists.sources && element('dataRefs', {count: lists.sources.length}, lists.sources)
      ),
    viewsXml,
    list('mergeCells', lists.merges, true),
    parts.phonetics,
    formats.rules,
    checks.validations,
    list('hyperlinks', lists.links),
    own.print,
    own.margins,
    own.setup,
    own.header,
    own.rowBreaks,
    own.colBreaks,
    list('customProperties', lists.customs),
    list('cellWatches', lists.watches),
    list('ignoredErrors', lists.ignored),
    drawing,
    legacy,
    legacyHeader,
    picture,
    list('oleObjects', lists.objects),
    list('controls', lists.controls),
    list('tableParts', lists.tables, true),
    list('extLst', ext.length ? ext : undefined),
  ];
  const text = items => items.flat(Infinity).filter(Boolean).join('');
  const [tag, namespaces] = ROOTS[kind];
  return [
    Buffer.from(
      `${HEAD}<${tag} ${namespaces}>${text(before)}${kind === 'dialogsheet' ? '' : '<sheetData>'}`
    ),
    ...(kind === 'dialogsheet' ? [] : chunks),
    Buffer.from(`${kind === 'dialogsheet' ? '' : '</sheetData>'}${text(after)}</${tag}>`),
  ];
};

const CELLS = 'http://schemas.microsoft.com/office/excel/2006/main';
const USUAL = `xmlns="${MAIN}" xmlns:r="${REL}"`;
const ROOTS = {
  worksheet: ['worksheet', USUAL],
  dialogsheet: ['dialogsheet', USUAL],
  macrosheet: ['xm:macrosheet', `${USUAL} xmlns:xm="${CELLS}"`],
};

const viewOf = fields => {
  const flags = fields.u16();
  const view = VIEWS[fields.u32()];
  const [top, left] = [fields.u32(), fields.u32()];
  const colorId = fields.u8();
  fields.take(3);
  const [scale, normal, preview, layout] = [fields.u16(), fields.u16(), fields.u16(), fields.u16()];
  return {
    windowProtection: yes(flags & 1),
    showFormulas: yes(flags & 2),
    showGridLines: no(flags & 4),
    showRowColHeaders: no(flags & 8),
    showZeros: no(flags & 0x10),
    rightToLeft: yes(flags & 0x20),
    tabSelected: yes(flags & 0x40),
    showRuler: no(flags & 0x80),
    showOutlineSymbols: no(flags & 0x100),
    defaultGridColor: no(flags & 0x200),
    showWhiteSpace: flags & 0x400 ? 0 : undefined,
    view,
    topLeftCell: top || left ? cellOf(top, left) : undefined,
    colorId: flags & 0x200 ? undefined : colorId,
    zoomScale: scale && scale !== 100 ? scale : undefined,
    zoomScaleNormal: normal || undefined,
    zoomScaleSheetLayoutView: preview || undefined,
    zoomScalePageLayoutView: layout || undefined,
    workbookViewId: fields.u32(),
  };
};

const customViewOf = fields => {
  const guid = fields.guid();
  fields.u32();
  const [scale, colorId, flags] = [fields.u32(), fields.u32(), fields.u32()];
  const [row, , col] = fields.left >= 16 ? fields.range() : [0, 0, 0];
  const bit = at => (flags >>> at) & 1;
  let view;
  if (bit(27)) view = 'pageLayout';
  else if (bit(26)) view = 'pageBreakPreview';
  return {
    guid,
    scale: scale === 100 ? undefined : scale,
    colorId: colorId === 64 ? undefined : colorId,
    showPageBreaks: yes(bit(0)),
    showFormulas: yes(bit(1)),
    showGridLines: no(bit(2)),
    showRowCol: no(bit(3)),
    outlineSymbols: no(bit(4)),
    zeroValues: no(bit(5)),
    fitToPage: yes(bit(10)),
    printArea: yes(bit(11)),
    filter: yes(bit(13)),
    showAutoFilter: yes(bit(14)),
    hiddenRows: yes((flags >>> 19) & 3),
    hiddenColumns: yes(bit(21)),
    state: SHEET_STATES[(flags >>> 22) & 3],
    filterUnique: yes(bit(25)),
    view,
    topLeftCell: row || col ? cellOf(row, col) : undefined,
  };
};

module.exports = {readSheet};
