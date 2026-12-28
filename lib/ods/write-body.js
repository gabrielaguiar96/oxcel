/* eslint-disable max-classes-per-file */
// The sheets of a workbook as those of an .ods
const {element, attributesOf, xmlEncode} = require('./xml');
const {toOpen, openSheet, UnknownFormula} = require('./formulas');
const {paragraphs} = require('./write-texts');
const {RuleWriter} = require('./write-rules');
const {pageOf, printAreasOf} = require('./write-page');
const {inches} = require('./units');
const {MAX_ROW, MAX_COLUMN} = require('../utils/shared-formula');
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const {SheetSizes, toEmu} = require('../utils/sheet-sizes');
const {isEmptyStyle} = require('../doc/cell');
const {ValueType} = require('../doc/enums');

const EMU = 914400;
const ofEmu = emu => inches(emu / EMU);
// that of Excel, in digits
const COLUMN_WIDTH = 64 / 7;
const ROW_HEIGHT = 15;
const DATE_FORMAT = 'mm-dd-yy';
const DAY = 864e5;

const n2l = col => colCache.n2l(col);
const EMPTY = '<table:table-cell/>';

// 'Data.A1:Data.B2'. LibreOffice always writes both ends of some
const addressOf = (name, {top, left, bottom, right}, isRange) => {
  const sheet = openSheet(name);
  const first = `${sheet}.${n2l(left)}${top}`;
  return !isRange && top === bottom && left === right
    ? first
    : `${first}:${sheet}.${n2l(right)}${bottom}`;
};

const pad = (number, size = 2) => `${number}`.padStart(size, '0');
// the parts of a second, without the zeros at the end
const partOf = ms => (ms ? `.${pad(ms, 3).replace(/0+$/, '')}` : '');
const dateText = date => {
  const text = date.toISOString();
  return date.getTime() % DAY === 0
    ? text.slice(0, 10)
    : text.slice(0, 19) + partOf(date.getUTCMilliseconds());
};
// [value, text] of a time, from its days
const timeTexts = days => {
  const all = Math.round(Math.abs(days) * DAY);
  const [hours, minutes, seconds] = [
    Math.floor(all / 36e5),
    Math.floor(all / 6e4) % 60,
    Math.floor(all / 1000) % 60,
  ].map(value => pad(value));
  const minus = days < 0 ? '-' : '';
  const part = partOf(all % 1000);
  return [
    `${minus}PT${hours}H${minutes}M${seconds}${part}S`,
    `${minus}${hours}:${minutes}:${seconds}${part}`,
  ];
};

// 'report.xlsx' is next to the file, and the file itself is the first folder
const linkOf = target => {
  if (target[0] === '#') {
    const at = target.lastIndexOf('!');
    const place = at < 0 ? target.slice(1) : `${target.slice(1, at)}.${target.slice(at + 1)}`;
    return `#${encodeURI(place)}`;
  }
  if (/^[a-z]:[\\/]/i.test(target)) return `file:///${target.replace(/\\/g, '/')}`;
  if (/^[a-z][a-z\d+.-]*:|^[\\/]/i.test(target)) return target;
  return `../${target.replace(/\\/g, '/')}`;
};

// Rows or columns with their groups and those that are on each page. `hiddenAt(index)` tells if a group
// that starts there is closed
class Nest {
  constructor(kind, isClosedAt) {
    this.group = `table:table-${kind}-group`;
    this.header = `table:table-header-${kind}s`;
    this.isClosedAt = isClosedAt;
    this.level = 0;
    this.isHeader = false;
    this.xml = [];
  }

  put(xml, level, isHeader, index) {
    if (this.isHeader && (level !== this.level || !isHeader)) this._setHeader(false);
    for (; this.level > level; this.level--) this.xml.push(`</${this.group}>`);
    while (this.level < level) {
      this.level++;
      const isClosed = this.isClosedAt(index, this.level);
      this.xml.push(`<${this.group}${isClosed ? ' table:display="false"' : ''}>`);
    }
    if (isHeader && !this.isHeader) this._setHeader(true);
    this.xml.push(xml);
  }

  _setHeader(isHeader) {
    this.isHeader = isHeader;
    this.xml.push(`<${isHeader ? '' : '/'}${this.header}>`);
  }

  end() {
    this.put('', 0, false);
    return this.xml;
  }
}

// The same thing one after another is there once, with a number
class Repeats {
  constructor(tag, countName) {
    this.tag = tag;
    this.countName = countName;
    this.xml = '';
    this.count = 0;
  }

  add(tag, attributes, content, count) {
    if (this.count && !content && !this.content && tag === this.tag && attributes === this.last) {
      this.count += count;
      return;
    }
    this._flush();
    Object.assign(this, {tag, last: attributes, content, count});
  }

  _flush() {
    if (!this.count) return;
    const {tag, last, content, count} = this;
    const repeat = count > 1 ? ` ${this.countName}="${count}"` : '';
    this.xml += content
      ? `<${tag}${repeat}${last}>${content}</${tag}>`
      : `<${tag}${repeat}${last}/>`;
    this.count = 0;
  }

  // what is at the end and says nothing need not be there
  end(isAll) {
    if (isAll || this.last || this.content || this.tag !== 'table:table-cell') this._flush();
    return this.xml;
  }
}

const sizeOf = (text, name) => {
  const [, first, last = first] = /^\$?([A-Z]+|\d+)(?::\$?([A-Z]+|\d+))?$/i.exec(text || '') || [];
  if (!first) return undefined;
  const places = [first, last].map(place =>
    /\d/.test(place) ? +place : colCache.l2n(place.toUpperCase())
  );
  return places.some(place => !(place >= 1))
    ? undefined
    : {first: places[0], last: places[1], name};
};
const isIn = (range, from) => !!range && from >= range.first && from <= range.last;

class SheetWriter {
  // `book`: {styles, headerStyles, colorOf, warn, tables, date1904, defaultFont, pictures, pages, validations,
  // validationNames}
  constructor(worksheet, book) {
    Object.assign(this, {worksheet, book, styles: book.styles});
    this.warn = kind => book.warn(kind, worksheet);
    this.addressOf = (area, isRange) => addressOf(worksheet.name, area, isRange);
    // the cell that is written now, for the tables of its formula
    this.place = undefined;
    this.tableOf = name => {
      if (name) return book.tables.get(name.toLowerCase());
      const {place} = this;
      return (
        place &&
        [...book.tables.values()].find(
          ({sheet, top, left, bottom, right}) =>
            sheet === worksheet.name &&
            place.row >= top &&
            place.row <= bottom &&
            place.col >= left &&
            place.col <= right
        )
      );
    };
  }

  // the parts of the element, in order
  write() {
    const {worksheet, book, styles} = this;
    const {name, state, views, properties = {}, pageSetup = {}} = worksheet;
    const page = pageOf(worksheet, book.pages.length + 1, {
      styles: book.headerStyles,
      warn: this.warn,
    });
    book.pages.push(page);
    const isRight = (views || []).some(({rightToLeft}) => rightToLeft);
    const style = styles.tableOf(
      {
        'table:display': /^(?:very)?hidden$/i.test(state) ? 'false' : 'true',
        'style:writing-mode': isRight ? 'rl-tb' : 'lr-tb',
        'table:tab-color': properties.tabColor && book.colorOf(properties.tabColor),
      },
      page.name
    );
    if (state === 'veryHidden') this.warn('veryHidden');
    const rules = new RuleWriter({
      ...book,
      addressOf: this.addressOf,
      tableOf: this.tableOf,
      warn: this.warn,
    });
    this.validations = rules.validationsOf(worksheet.dataValidations.model, book.validations);
    this.titles = {
      rows: sizeOf(pageSetup.printTitlesRow),
      columns: sizeOf(pageSetup.printTitlesColumn),
    };
    this._setShapes();
    this._setMerges();
    const areas = printAreasOf(worksheet).map(area => this.addressOf(area, true));
    const protection = this._protection();
    const columns = this._columns();
    const rows = this._rows();
    const open = `<table:table${attributesOf({
      'table:name': name,
      'table:style-name': style,
      'table:protected': protection && 'true',
      'table:print-ranges': areas.length ? areas.join(' ') : undefined,
    })}>`;
    return [
      open,
      protection,
      this.floating.length && element('table:shapes', undefined, this.floating),
      ...columns,
      ...rows,
      element('table:named-expressions', undefined, book.localNames.get(worksheet)),
      rules.formatsXml(worksheet.conditionalFormattings),
      '</table:table>',
    ].filter(Boolean);
  }

  _protection() {
    const {sheetProtection: options} = this.worksheet;
    if (!options || options.sheet === false) return undefined;
    if (options.hashValue || options.password) this.warn('protection');
    const may = (key, isUsual) =>
      (options[key] === undefined ? isUsual : options[key]) ? 'true' : undefined;
    return element('loext:table-protection', {
      'loext:select-protected-cells': may('selectLockedCells', true),
      'loext:select-unprotected-cells': may('selectUnlockedCells', true),
      'loext:insert-columns': may('insertColumns'),
      'loext:insert-rows': may('insertRows'),
      'loext:delete-columns': may('deleteColumns'),
      'loext:delete-rows': may('deleteRows'),
      'loext:use-autofilter': may('autoFilter'),
      'loext:use-pivot': may('pivotTables'),
    });
  }

  // ===========================================================================================
  // Columns

  _columns() {
    const {worksheet, styles, titles} = this;
    const {defaultColWidth} = worksheet.properties || {};
    const usual = defaultColWidth || COLUMN_WIDTH;
    const list = (worksheet.columns || []).slice(0, MAX_COLUMN);
    this.columnStyles = list.map(column =>
      column && column.style ? styles.cellOf(column.style).name : undefined
    );
    this.hasStyledColumn = this.columnStyles.some(Boolean);
    const levelOf = i => (list[i] && Math.min(7, list[i].outlineLevel || 0)) || 0;
    const nest = new Nest('column', (from, level) => {
      let i = from;
      for (; i < list.length && levelOf(i) >= level; i++) if (!list[i].hidden) return false;
      return true;
    });
    const at = i => {
      const column = list[i];
      const width = column && column.isCustomWidth ? column.width : usual;
      const isHidden = !!column && (column.hidden || width === 0);
      return attributesOf({
        'table:style-name': styles.columnOf(width || usual),
        'table:visibility': isHidden ? 'collapse' : undefined,
        'table:default-cell-style-name': this.columnStyles[i] || 'Default',
      });
    };
    const count = Math.max(
      list.length,
      titles.columns ? Math.min(titles.columns.last, MAX_COLUMN) : 0
    );
    const plain = at(count);
    let from = 0;
    let own = count ? at(0) : plain;
    const isTitle = i => isIn(titles.columns, i + 1);
    while (from < MAX_COLUMN) {
      const start = from;
      const attributes = own;
      if (from >= count) {
        from = MAX_COLUMN;
      } else {
        do {
          from++;
          own = from < count ? at(from) : plain;
        } while (
          from < count &&
          own === attributes &&
          levelOf(from) === levelOf(start) &&
          isTitle(from) === isTitle(start)
        );
      }
      const repeat = from - start > 1 ? ` table:number-columns-repeated="${from - start}"` : '';
      nest.put(
        `<table:table-column${attributes}${repeat}/>`,
        levelOf(start),
        isTitle(start),
        start
      );
    }
    return nest.end();
  }

  // ===========================================================================================
  // What is not in the cells

  _setMerges() {
    this.merges = Object.values(this.worksheet._merges).map(({top, left, bottom, right}) => ({
      top,
      left,
      bottom,
      right,
    }));
    this.merges.forEach(({top, left, bottom, right}) => {
      this._specialAt(top, left).span =
        ` table:number-columns-spanned="${right - left + 1}"` +
        ` table:number-rows-spanned="${bottom - top + 1}"`;
    });
  }

  // what a cell has, also one that is not in the workbook
  _specialAt(row, col) {
    if (!this.specials.has(row)) this.specials.set(row, new Map());
    const own = this.specials.get(row);
    if (!own.has(col)) own.set(col, {frames: '', span: ''});
    return own.get(col);
  }

  _setShapes() {
    const {worksheet, book, styles} = this;
    this.specials = new Map();
    this.floating = [];
    const sizes = new SheetSizes(worksheet);
    const positionOf = ({nativeCol, nativeColOff, nativeRow, nativeRowOff}) => [
      sizes.columns.positionOf(nativeCol, nativeColOff),
      sizes.rows.positionOf(nativeRow, nativeRowOff),
    ];
    worksheet._media.forEach((image, i) => {
      if (image.type === 'background') this.warn('background');
      if (image.type !== 'image' || image.isInShape) return;
      const path = book.pictures.pathOf(image.imageId);
      if (!path) return;
      const {
        range: {tl, br, ext, editAs},
        hyperlinks,
      } = image.model;
      const [x, y] = positionOf(tl);
      const end = br && positionOf(br);
      const [width, height] =
        ext || !end
          ? [toEmu((ext && ext.width) || 1), toEmu((ext && ext.height) || 1)]
          : [end[0] - x, end[1] - y];
      const isFloating = editAs === 'absolute';
      const look = image.look || {};
      const frame = element(
        'draw:frame',
        {
          'draw:z-index': i,
          'draw:name': look.name || `Image ${i + 1}`,
          'draw:style-name': styles.graphicOf(),
          'table:end-cell-address':
            end && !isFloating && editAs !== 'oneCell'
              ? this.addressOf({
                  top: br.nativeRow + 1,
                  left: br.nativeCol + 1,
                  bottom: br.nativeRow + 1,
                  right: br.nativeCol + 1,
                })
              : undefined,
          'table:end-x':
            end && !isFloating && editAs !== 'oneCell' ? ofEmu(br.nativeColOff) : undefined,
          'table:end-y':
            end && !isFloating && editAs !== 'oneCell' ? ofEmu(br.nativeRowOff) : undefined,
          'svg:x': ofEmu(isFloating ? x : tl.nativeColOff),
          'svg:y': ofEmu(isFloating ? y : tl.nativeRowOff),
          'svg:width': ofEmu(Math.max(1, width)),
          'svg:height': ofEmu(Math.max(1, height)),
        },
        element('draw:image', {
          'xlink:href': path,
          'xlink:type': 'simple',
          'xlink:show': 'embed',
          'xlink:actuate': 'onLoad',
        }),
        look.description && element('svg:desc', undefined, xmlEncode(`${look.description}`))
      );
      const link = hyperlinks && hyperlinks.hyperlink;
      const xml = link
        ? element('draw:a', {'xlink:href': linkOf(link), 'xlink:type': 'simple'}, frame)
        : frame;
      if (isFloating) this.floating.push(xml);
      else this._specialAt(tl.nativeRow + 1, tl.nativeCol + 1).frames += xml;
    });
  }

  // ===========================================================================================
  // Rows

  _rows() {
    const {worksheet, styles, titles, specials} = this;
    const {defaultRowHeight = ROW_HEIGHT} = worksheet.properties || {};
    const rows = worksheet._rows;
    // a break is after the row that has it
    const breaks = new Set((worksheet.rowBreaks || []).map(({id}) => +id + 1));

    // where a row is not like the one before
    const marks = [1];
    const mark = (first, last) => {
      if (first <= MAX_ROW) marks.push(first);
      if (last < MAX_ROW) marks.push(last + 1);
    };
    const levels = [];
    rows.forEach((row, i) => {
      if (!row) return;
      mark(i + 1, i + 1);
      if (row.outlineLevel) levels[i] = Math.min(7, row.outlineLevel);
    });
    breaks.forEach(number => mark(number, number));
    specials.forEach((own, number) => mark(number, number));
    if (titles.rows) mark(titles.rows.first, titles.rows.last);
    const areas = [...this.merges.map(area => ({...area, isMerge: true})), ...this.validations];
    areas.sort((a, b) => a.top - b.top);
    areas.forEach(({top, bottom}) => mark(top, bottom));
    const places = Float64Array.from(marks).sort();

    const nest = new Nest('row', (from, level) => {
      for (let i = from; (levels[i] || 0) >= level; i++) if (!rows[i].hidden) return false;
      return true;
    });
    let next = 0;
    let active = [];
    // rows without anything in them
    let last;
    const flush = () => {
      if (!last) return;
      const repeat = last.count > 1 ? ` table:number-rows-repeated="${last.count}"` : '';
      nest.put(
        `<table:table-row${last.attributes}${repeat}>${last.cells}</table:table-row>`,
        last.level,
        last.isTitle,
        last.from - 1
      );
      last = undefined;
    };
    for (let k = 0; k < places.length; k++) {
      const from = places[k];
      if (from === places[k + 1]) continue;
      const count = (k + 1 < places.length ? places[k + 1] : MAX_ROW + 1) - from;
      if (active.length) active = active.filter(({bottom}) => bottom >= from);
      for (; next < areas.length && areas[next].top <= from; next++) active.push(areas[next]);
      const row = rows[from - 1];
      const height = row && row.height;
      const isOwn = !!height && !row._hasAutoHeight;
      const isUsual = defaultRowHeight === ROW_HEIGHT;
      const attributes = attributesOf({
        'table:style-name': styles.rowOf(
          height || defaultRowHeight,
          breaks.has(from),
          !isOwn && (!!height || isUsual)
        ),
        'table:visibility': row && row.hidden ? 'collapse' : undefined,
      });
      const cells = this._cells(row, from, active, specials.get(from));
      const level = levels[from - 1] || 0;
      const isTitle = isIn(titles.rows, from);
      if (
        last &&
        !this.hasContent &&
        !last.hasContent &&
        last.attributes === attributes &&
        last.cells === cells &&
        last.level === level &&
        last.isTitle === isTitle
      ) {
        last.count += count;
        continue;
      }
      flush();
      last = {attributes, cells, level, isTitle, count, from, hasContent: this.hasContent};
    }
    flush();
    return nest.end();
  }

  // The cells of a row. Sets `hasContent`
  _cells(row, number, active, specials) {
    this.hasContent = false;
    const slots = row ? row._slots : [];
    const list = new Repeats('table:table-cell', 'table:number-columns-repeated');
    const rowStyle =
      row && !isEmptyStyle(row.style) ? this.styles.cellOf(row.style).name : undefined;
    const usual = rowStyle ? ` table:style-name="${rowStyle}"` : '';
    let col = 1;
    const gap = to => {
      if (to >= col) list.add('table:table-cell', usual, '', to - col + 1);
      col = to + 1;
    };
    if (!active.length && !specials) {
      for (let i = 0; i < slots.length; i++) {
        if (slots[i] === undefined) continue;
        if (i + 1 > col) gap(i);
        this._cell(list, row._cellAt(i), number, i + 1, rowStyle);
        col = i + 2;
      }
    } else {
      this._mixedCells(list, {row, slots, number, active, specials, rowStyle, usual});
      ({col} = this);
    }
    if (usual) gap(MAX_COLUMN);
    return list.end() || EMPTY;
  }

  _mixedCells(list, {row, slots, number, active, specials, rowStyle, usual}) {
    const cuts = [1];
    slots.forEach((slot, i) => slot !== undefined && cuts.push(i + 1, i + 2));
    if (specials) specials.forEach((own, col) => cuts.push(col, col + 1));
    active.forEach(({left, right}) => cuts.push(left, right + 1));
    const places = Float64Array.from(cuts).sort();
    this.col = 1;
    for (let k = 0; k < places.length - 1; k++) {
      const left = places[k];
      const count = places[k + 1] - left;
      if (!count) continue;
      let covering;
      let validation;
      active.forEach(area => {
        if (area.left > left || area.right < left) return;
        if (!area.isMerge) validation = area.name;
        else if (area.top !== number || area.left !== left) covering = area;
      });
      const special = specials && specials.get(left);
      const tag = covering ? 'table:covered-table-cell' : 'table:table-cell';
      const more =
        (validation ? ` table:content-validation-name="${validation}"` : '') +
        (special ? special.span : '');
      const frames = special ? special.frames : '';
      const cell = slots[left - 1] === undefined ? undefined : row._cellAt(left - 1);
      if (cell) {
        this._cell(list, cell, number, left, rowStyle, {tag, more, frames, isCovered: !!covering});
      } else {
        if (frames || (special && special.span)) this.hasContent = true;
        list.add(tag, usual + more, frames, count);
      }
      this.col = left + count;
    }
  }

  _cell(
    list,
    cell,
    row,
    col,
    rowStyle,
    {tag = 'table:table-cell', more = '', frames = '', isCovered} = {}
  ) {
    const {styles} = this;
    const {type} = cell;
    // not `style`, that makes a copy for each cell of those that share one
    const {_style: style} = cell;
    let value = null;
    let formula;
    let model;
    if (!isCovered && type !== ValueType.Null && type !== ValueType.Merge) {
      model = cell.value;
      value = model;
      if (type === ValueType.Formula) {
        ({formula} = cell);
        value = cell.result;
      }
    }
    const own = styles.cellOf(style, value instanceof Date ? DATE_FORMAT : undefined);
    const columnStyle = this.columnStyles[col - 1];
    // the cell says nothing if it is like its column
    let name = own.name === columnStyle ? undefined : own.name || 'Default';
    if (rowStyle && !name) name = own.name || 'Default';
    let attributes = name ? ` table:style-name="${name}"` : '';
    attributes += more;
    let content = '';
    let link;
    if (value !== null && value !== undefined && typeof value === 'object' && value.hyperlink) {
      link = value;
      value = value.text;
    } else if (formula !== undefined && model.hyperlink) {
      link = model;
    }
    if (formula !== undefined) {
      attributes += this._formula(formula, model, row, col);
    }
    if (value !== null && value !== undefined) {
      const made = this._value(value, own, style, link, formula !== undefined);
      attributes += made[0];
      content = made[1];
    }
    const note = cell._comment && !isCovered ? this._note(cell._comment.model.note) : '';
    content = note + frames + content;
    if (content || formula !== undefined || (more && more.includes('spanned')))
      this.hasContent = true;
    list.add(tag, attributes, content, 1);
  }

  _formula(formula, model, row, col) {
    if (model.shareType === 'dataTable' || model.dataTable) {
      this.warn('formulas');
      return '';
    }
    this.place = {row, col};
    let text;
    try {
      text = toOpen(`${formula}`.replace(/^\s*=/, ''), {tableOf: this.tableOf, row});
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      this.warn('formulas');
      return '';
    }
    let attributes = ` table:formula="${xmlEncode(text).replace(/\n/g, '&#10;')}"`;
    if (model.shareType === 'array') {
      const {top, left, bottom, right} = colCache.decode(model.ref || cell1(row, col));
      const [columns, rows] = left === undefined ? [1, 1] : [right - left + 1, bottom - top + 1];
      attributes +=
        ` table:number-matrix-columns-spanned="${columns}"` +
        ` table:number-matrix-rows-spanned="${rows}"`;
    }
    return attributes;
  }

  // [attributes, content]
  _value(value, {kind}, style, link, isFormula) {
    const attributes = link && {
      'xlink:href': linkOf(`${link.hyperlink}`),
      'xlink:type': 'simple',
      'office:title': link.tooltip,
    };
    const text = own => paragraphs([{text: own}], attributes);
    switch (typeof value) {
      case 'number': {
        if (!Number.isFinite(value)) return this._error('#NUM!', isFormula);
        const type = kind === 'percentage' ? kind : 'float';
        const shown = `${value}`;
        return [
          ` office:value-type="${type}" office:value="${shown}"`,
          link ? text(shown) : `<text:p>${shown}</text:p>`,
        ];
      }
      case 'string':
        return [' office:value-type="string"', text(value)];
      case 'boolean':
        return [
          ` office:value-type="boolean" office:boolean-value="${value}"`,
          text(value ? 'TRUE' : 'FALSE'),
        ];
      case 'object':
        break;
      default:
        return ['', text(`${value}`)];
    }
    if (value instanceof Date) return this._date(value, kind, text);
    if (value.richText) {
      const font = style.font || this.book.defaultFont;
      const runs = value.richText.map(run => ({
        text: `${run.text === undefined ? '' : run.text}`,
        style: run.font ? this.styles.spanOf(run.font, font) : undefined,
      }));
      return [' office:value-type="string"', paragraphs(runs, attributes)];
    }
    if (value.imageId !== undefined) this.warn('cellPictures');
    if (value.error) return this._error(value.error, isFormula);
    return [
      ' office:value-type="string"',
      text(value.text === undefined ? JSON.stringify(value) : `${value.text}`),
    ];
  }

  // an error that no formula makes is a formula here
  _error(error, isFormula) {
    const formula = isFormula ? '' : ` table:formula="of:=${xmlEncode(error)}"`;
    return [
      `${formula} office:value-type="string" office:string-value="" calcext:value-type="error"`,
      `<text:p>${xmlEncode(error)}</text:p>`,
    ];
  }

  _date(date, kind, text) {
    if (Number.isNaN(date.getTime())) return ['', ''];
    const {date1904} = this.book;
    const serial = utils.dateToExcel(date, date1904);
    const year = date.getUTCFullYear();
    if (kind === 'time') {
      const [value, shown] = timeTexts(serial);
      return [` office:value-type="time" office:time-value="${value}"`, text(shown)];
    }
    if (kind !== 'date' || year < 0 || year > 9999)
      return [` office:value-type="float" office:value="${serial}"`, text(`${serial}`)];
    const value = dateText(date);
    return [
      ` office:value-type="date" office:date-value="${value}"`,
      text(value.replace('T', ' ')),
    ];
  }

  _note({texts = [], author, visible}) {
    const runs = texts.map(({text, font}) => ({
      text: `${text === undefined ? '' : text}`,
      style: font ? this.styles.spanOf(font, {}) : undefined,
    }));
    return element(
      'office:annotation',
      {'office:display': visible ? 'true' : undefined},
      author && element('dc:creator', undefined, xmlEncode(`${author}`)),
      paragraphs(runs)
    );
  }
}

const cell1 = (row, col) => `${n2l(col)}${row}`;

module.exports = {SheetWriter, addressOf};
