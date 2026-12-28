// The sheets of an .ods, row by row: no more than one row of the file is there as a tree
const {parse, node, childrenOf, childOf, textOf} = require('./xml');
const {toExcel, excelSheet, UnknownFormula} = require('./formulas');
const {readText} = require('./texts');
const {Styles, colorOf} = require('./styles');
const {Areas} = require('./rules');
const {printAreaOf} = require('./page');
const {toEmu, toPixels, toPoints, toWidth, round, isTrue} = require('./units');
const {LimitError, checkSizes} = require('../engine/limits');
const {MAX_ROW, MAX_COLUMN} = require('../utils/shared-formula');
const colCache = require('../utils/col-cache');
const utils = require('../utils/utils');
const {SheetSizes} = require('../utils/sheet-sizes');
const Note = require('../doc/note');

const TABLE = 'table:table';
const ROW = 'table:table-row';
const COLUMN = 'table:table-column';
const CELLS = ['table:table-cell', 'table:covered-table-cell'];
const GROUPS = ['table:table-row-group', 'table:table-column-group'];
const HEADERS = ['table:table-header-rows', 'table:table-header-columns'];
// no more than one cell of the file is as big as this in memory
const CELL_SIZE = 40;
const MAX_PLAIN = 1000;
const MAX_LEVEL = 7;
// Empty cells with a format that a file says once. Some have them in all of the 65536 rows of an old sheet
const MAX_EMPTY = 100000;
// the 64 pixels of a column in Excel, in digits
const DEFAULT_WIDTH = 64 / 7;

const PICTURES = {
  png: 'png',
  jpg: 'jpeg',
  jpeg: 'jpeg',
  jfif: 'jpeg',
  gif: 'gif',
  bmp: 'bmp',
  tif: 'tiff',
  tiff: 'tiff',
  emf: 'emf',
  wmf: 'wmf',
};
// what is no picture and no shape
const NO_SHAPE = ['svg:title', 'svg:desc', 'draw:glue-point'];

const repeatOf = (attributes, name, max) =>
  Math.min(Math.max(1, parseInt(attributes[name], 10) || 1), max);

// the errors that Excel has. LibreOffice writes the words of its language, or a number
const ERRORS = [
  [/^#N(?:AME|OM)|^Err:5(?:08|09|25)/i, '#NAME?'],
  [/^#N\/|^#NV|^Err:32767/i, '#N/A'],
  [/^#REF|^#BEZUG|^Err:524/i, '#REF!'],
  [/^#DIV|^Err:532/i, '#DIV/0!'],
  [/^#N[UÚ]M|^#ZAHL|^Err:50[23]/i, '#NUM!'],
  [/^#NULL|^#NULO|^Err:521/i, '#NULL!'],
];
const errorOf = text => ({error: (ERRORS.find(([rx]) => rx.test(text)) || [0, '#VALUE!'])[1]});

const DATE = /^(-?\d+)-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?Z?$/;
const TIME =
  /^(-)?P(?:(\d+)Y)?(?:(\d+)M)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:[.,]\d+)?)S)?)?$/;

const daysOf = (hours, minutes, seconds) => {
  const all = (hours * 60) + +minutes;
  return ((all * 60) + +seconds) / 86400;
};
// the number that Excel has for a day
const dayOf = (text, date1904) => {
  const [, year, month, day, hours = 0, minutes = 0, seconds = 0] = DATE.exec(text) || [];
  if (!year) return undefined;
  const date = new Date(0);
  date.setUTCFullYear(+year, month - 1, +day);
  const days = Math.round(date.getTime() / 864e5) + utils.epochOf(date1904);
  return days + daysOf(hours, minutes, seconds);
};
const timeOf = text => {
  const [all, minus, , , days = 0, hours = 0, minutes = 0, seconds = '0'] = TIME.exec(text) || [];
  if (!all) return undefined;
  const value = +days + daysOf(hours, minutes, seconds.replace(',', '.'));
  return minus ? -value : value;
};

class Body {
  // `names` has the name here of each sheet of the file
  constructor(workbook, {styles, rules, names, only, newCounter, warn, picture, date1904}) {
    Object.assign(this, {
      workbook,
      styles,
      rules,
      names,
      only,
      newCounter,
      warn,
      picture,
      date1904,
    });
    this.rename = name => names.get(name) || name;
    this.sheets = new Map();
    this.unpacked = 0;
    this.formulas = new Map();
  }

  // for the cells that the file has only once
  _spend(cells) {
    this.unpacked += cells * CELL_SIZE;
    checkSizes([this.unpacked], 0, []);
  }

  // gives the tree of the part without its sheets
  read(bytes, {onStart, onEnd}) {
    const root = node('', {});
    const open = [root];
    // the sheets, and the tables in them
    let depth = 0;
    let skipped = 0;
    parse(bytes, {
      open: (name, attributes) => {
        if (skipped) {
          skipped++;
          return;
        }
        const parent = open[open.length - 1];
        const next = node(name, attributes);
        if (name === TABLE) {
          if (!depth && parent.name !== 'office:spreadsheet') {
            // one of a link to another file, for example
            skipped = 1;
            return;
          }
          if (!depth) {
            if (!this.isStarted) onStart(root);
            this.isStarted = true;
          }
          depth++;
          if (depth === 1 && !this._start(attributes)) {
            depth = 0;
            skipped = 1;
            return;
          }
        } else if (depth === 1) {
          if (GROUPS.includes(name)) this._openGroup(name, attributes);
          else if (HEADERS.includes(name)) this._openHeader(name);
        }
        open.push(next);
        parent.children.push(next);
      },
      close: name => {
        if (skipped) {
          skipped--;
          return;
        }
        const own = open.pop();
        if (!depth) return;
        const parent = open[open.length - 1];
        if (name === TABLE) {
          depth--;
          if (!depth) {
            this._end(own);
            parent.children.pop();
          }
          return;
        }
        if (depth > 1) return;
        if (name === ROW) this._row(own);
        else if (name === COLUMN) this._column(own);
        else if (GROUPS.includes(name)) this._closeGroup(name);
        else if (HEADERS.includes(name)) this._closeHeader(name);
        else return;
        parent.children.pop();
      },
      text: text => {
        if (!skipped) open[open.length - 1].children.push(text);
      },
    });
    if (!this.isStarted) onStart(root);
    onEnd(root);
  }

  // ===========================================================================================
  // Sheets

  _start(attributes) {
    const name = attributes['table:name'] || '';
    // the cells of another file
    if (!this.names.has(name)) return false;
    const own = this.rename(name);
    const {styles} = this;
    const properties = styles.propertiesOf(
      'table',
      attributes['table:style-name'],
      'style:table-properties'
    );
    const sheet = this.workbook.addWorksheet(own);
    this.sheets.set(name, sheet);
    if (properties['table:display'] === 'false') sheet.state = 'hidden';
    const color = colorOf(properties['table:tab-color'] || properties['tableooo:tab-color']);
    if (color) sheet.properties.tabColor = color;
    if (properties['style:writing-mode'] === 'rl-tb')
      sheet.views = [{state: 'normal', rightToLeft: true}];
    this.sheet = sheet;
    this.count = this.newCounter();
    this.row = 0;
    this.column = 0;
    // from the first column on: {right, name}
    this.columnStyles = [];
    this.hasStyledColumn = false;
    this.levels = {[GROUPS[0]]: 0, [GROUPS[1]]: 0};
    this.titles = {};
    this.merges = [];
    this.shapes = [];
    this.validations = new Areas();
    this.maps = new Areas();
    this.isWanted = !this.only || this.only.includes(own);
    return this.isWanted;
  }

  _openGroup(name) {
    this.levels[name]++;
  }

  _closeGroup(name) {
    this.levels[name]--;
  }

  _openHeader(name) {
    const isRow = name === HEADERS[0];
    const titles = this.titles[name] || {first: (isRow ? this.row : this.column) + 1};
    this.titles[name] = titles;
  }

  _closeHeader(name) {
    this.titles[name].last = name === HEADERS[0] ? this.row : this.column;
  }

  _column({attributes}) {
    const {sheet, styles} = this;
    const first = this.column + 1;
    if (first > MAX_COLUMN) return;
    const repeat = repeatOf(attributes, 'table:number-columns-repeated', MAX_COLUMN - this.column);
    const last = this.column + repeat;
    this.column = last;
    const styleName = attributes['table:default-cell-style-name'];
    const cell = styles.cellOf(styleName);
    this.columnStyles.push({right: last, name: styleName});
    if (!cell.isPlain) this.hasStyledColumn = true;
    const properties = styles.propertiesOf(
      'table-column',
      attributes['table:style-name'],
      'style:table-column-properties'
    );
    const width = toWidth(properties['style:column-width']);
    const isHidden = ['collapse', 'filter'].includes(attributes['table:visibility']);
    const level = Math.min(this.levels[GROUPS[1]], MAX_LEVEL);
    if (properties['fo:break-before'] === 'page') this.warn('columnBreaks');
    // those until the end are the columns that nobody looks at
    if (last === MAX_COLUMN && repeat > 1 && !isHidden && !level) {
      if (width) this._setDefaultWidth(width);
      if (cell.isPlain) return;
    }
    for (let i = first; i <= last; i++) {
      const column = sheet.getColumn(i);
      if (width) column.width = width;
      if (isHidden) column.hidden = true;
      if (level) column.outlineLevel = level;
      if (!cell.isPlain) column.style = cell.style;
    }
  }

  // The columns before the last ones that are as wide as those have no width of their own
  _setDefaultWidth(width) {
    const {sheet} = this;
    if (Math.abs(width - DEFAULT_WIDTH) > 0.01) sheet.properties.defaultColWidth = width;
    (sheet.columns || []).forEach(column => {
      if (column.width === width) column.width = undefined;
    });
  }

  _columnStyle(col) {
    const found = this.columnStyles.find(({right}) => col <= right);
    return found && found.name;
  }

  _isLikeColumn({left, right, styleName}) {
    let start = 1;
    const isLike = this.columnStyles.every(({right: end, name}) => {
      const isIn = start <= right && end >= left;
      start = end + 1;
      return !isIn || name === styleName;
    });
    // the file may say nothing of the last columns
    return isLike && right < start;
  }

  _row(item) {
    const {attributes, children} = item;
    const {sheet, styles} = this;
    const top = this.row + 1;
    if (top > MAX_ROW) {
      // a longer sheet than one of Excel
      if (children.some(child => child.children && this._hasContent(child))) {
        throw new LimitError(
          `A sheet has more than ${MAX_ROW} rows, and Excel has no more`,
          'OXCEL_LIMIT'
        );
      }
      return;
    }
    const repeat = repeatOf(attributes, 'table:number-rows-repeated', MAX_ROW - this.row);
    const bottom = this.row + repeat;
    this.row = bottom;
    const usualStyle = attributes['table:default-cell-style-name'];
    let cells = [];
    let col = 1;
    let rowStyle;
    let hasContent = false;
    children.forEach(child => {
      if (!CELLS.includes(child.name)) return;
      const left = col;
      const own = child.attributes;
      const count = repeatOf(own, 'table:number-columns-repeated', MAX_COLUMN);
      const right = left + count - 1;
      col = right + 1;
      const isFull = this._hasContent(child);
      if (left > MAX_COLUMN) {
        if (isFull)
          throw new LimitError(
            `A sheet has more than ${MAX_COLUMN} columns, and Excel has no more`,
            'OXCEL_LIMIT'
          );
        return;
      }
      const end = Math.min(right, MAX_COLUMN);
      const validation = own['table:content-validation-name'];
      const styleName = own['table:style-name'] || usualStyle;
      if (validation !== undefined) this.validations.add(validation, top, left, bottom, end);
      if (
        styles.cellOf(styleName === undefined ? this._columnStyle(left) : styleName).maps.length
      ) {
        this.maps.add(
          styleName === undefined ? this._columnStyle(left) : styleName,
          top,
          left,
          bottom,
          end
        );
      }
      if (isFull) hasContent = true;
      else if (styleName === undefined) return;
      const cell = {left, right: end, item: child, styleName, isFull};
      if (!isFull && end === MAX_COLUMN && count > 1) {
        // the format of all of the row
        const {style, isPlain} = styles.cellOf(styleName);
        if (!isPlain) rowStyle = style;
        return;
      }
      // a cell without a format, in a column that has one
      const isOther = this.hasStyledColumn && count < MAX_PLAIN;
      if (isFull || isOther || !styles.cellOf(styleName).isPlain) cells.push(cell);
    });
    // those like their column need no cell
    if (!rowStyle) cells = cells.filter(cell => cell.isFull || !this._isLikeColumn(cell));
    // LibreOffice says how all of the sheet is, down to the last row
    const isRest = bottom === MAX_ROW && repeat > 1 && !hasContent;
    const {height, isBreak} = this._rowProperties(attributes['table:style-name']);
    if (isRest) {
      if (height) sheet.properties.defaultRowHeight = height;
      return;
    }

    const isHidden = ['collapse', 'filter'].includes(attributes['table:visibility']);
    const level = Math.min(this.levels[GROUPS[0]], MAX_LEVEL);
    if (isBreak && top > 1) sheet.getRow(top - 1).addPageBreak();
    if (!cells.length && !height && !isHidden && !level && !rowStyle) return;
    const size = repeat * (1 + cells.reduce((sum, {left, right}) => sum + right - left + 1, 0));
    if (size > MAX_EMPTY && repeat > 1 && !hasContent) {
      if (cells.length || rowStyle || isHidden) this.warn('emptyCells');
      else if (height) sheet.properties.defaultRowHeight = height;
      return;
    }
    if (repeat > 1) this._spend(size);
    for (let number = top; number <= bottom; number++) {
      const row = sheet.getRow(number);
      if (height) row.height = height;
      if (isHidden) row.hidden = true;
      if (level) row.outlineLevel = level;
      if (rowStyle) row.style = rowStyle;
      cells.forEach(cell => this._cells(row, number, cell));
    }
  }

  _rowProperties(name) {
    if (!this.rowStyles) this.rowStyles = new Map();
    let found = this.rowStyles.get(name);
    if (!found) {
      const properties = this.styles.propertiesOf('table-row', name, 'style:table-row-properties');
      const height = toPoints(properties['style:row-height']);
      found = {
        // Excel finds the others by itself
        height:
          height && !isTrue(properties['style:use-optimal-row-height'])
            ? round(height, 2)
            : undefined,
        isBreak: properties['fo:break-before'] === 'page',
      };
      this.rowStyles.set(name, found);
    }
    return found;
  }

  // ===========================================================================================
  // Cells

  _hasContent({attributes, children}) {
    return (
      attributes['office:value-type'] !== undefined ||
      attributes['table:formula'] !== undefined ||
      attributes['table:number-columns-spanned'] > 1 ||
      attributes['table:number-rows-spanned'] > 1 ||
      children.some(child => typeof child !== 'string')
    );
  }

  _cells(row, number, {left, right, item, styleName, isFull}) {
    const isCovered = item.name === CELLS[1];
    if (right - left) this._spend(right - left);
    let content;
    for (let col = left; col <= right; col++) {
      const cell = row.getCell(col);
      const {style, isPlain, kind} = this.styles.cellOf(
        styleName === undefined ? this._columnStyle(col) : styleName
      );
      // getCell gives it that of its column or its row
      if (!isPlain || styleName !== undefined) cell.style = style;
      if (isFull && isCovered) this._pictures(item, number, col);
      // what is under a merged cell is not there in Excel
      if (isFull && !isCovered) {
        // the same in all of them, but for a formula, which has the place in it
        content = this._content(
          item,
          {style, kind, name: styleName === undefined ? this._columnStyle(col) : styleName},
          number,
          col
        );
        if (content.numFmt) cell.style = {...style, numFmt: content.numFmt};
        if (content.isWrapped) cell.style = this._wrapped(cell.style);
        if (content.value !== null) {
          this.count(number, col);
          cell.value = content.value;
        }
        if (content.note) cell._setComment(Note.fromModel(content.note));
      }
    }
  }

  _wrapped(style) {
    if (!this.wrapped) this.wrapped = new Map();
    if (!this.wrapped.has(style))
      this.wrapped.set(style, {...style, alignment: {...style.alignment, wrapText: true}});
    return this.wrapped.get(style);
  }

  // a picture can start in a cell that another one covers
  _pictures({children}, row, col) {
    children.forEach(child => {
      if (typeof child !== 'string' && child.name.startsWith('draw:'))
        this._shape(child, {row, col});
    });
  }

  // {value, numFmt, note} of a cell
  _content(item, {style, name}, row, col) {
    const {attributes, children} = item;
    const {styles} = this;
    const spans = ['columns', 'rows'].map(
      kind => parseInt(attributes[`table:number-${kind}-spanned`], 10) || 1
    );
    if (spans[0] > 1 || spans[1] > 1) {
      this.merges.push({
        top: row,
        left: col,
        bottom: Math.min(MAX_ROW, row + spans[1] - 1),
        right: Math.min(MAX_COLUMN, col + spans[0] - 1),
      });
    }
    const result = {value: null};
    children.forEach(child => {
      if (typeof child === 'string' || child.name.startsWith('text:')) return;
      if (child.name === 'office:annotation') result.note = this._note(child);
      else if (child.name === TABLE) this.warn('subTables');
      else if (child.name.startsWith('draw:') || child.name.startsWith('dr3d:'))
        this._shape(child, {row, col});
      else if (child.name === 'table:detective') this.warn('detective');
    });

    const cell = styles.cellOf(name);
    const text = readText(item, names => this._spanFont(names, cell));
    const kind =
      attributes['calcext:value-type'] === 'error' ? 'error' : attributes['office:value-type'];
    let value = this._value(kind, attributes, text, style, result);
    // OpenOffice says that an error is 0
    const isError =
      attributes['table:formula'] !== undefined &&
      value === 0 &&
      /^(?:Err:\d+|#[^\s#]+[!?]|#N\/A)$/.test(text.text);
    if (isError) value = errorOf(text.text);
    // Excel shows the lines of a text only so
    if (text.text.includes('\n') && !(style.alignment && style.alignment.wrapText))
      result.isWrapped = true;
    const formula = this._formula(attributes['table:formula']);
    if (formula !== undefined) {
      const isOwn =
        // LibreOffice writes these as formulas
        (kind === 'boolean' && formula === (value ? 'TRUE' : 'FALSE')) ||
        (kind === 'error' && value && formula === value.error);
      if (!isOwn) {
        if (value && value.richText) value = text.text;
        value = {formula, result: value === null ? undefined : value};
        const [columns, rows] = ['columns', 'rows'].map(axis =>
          parseInt(attributes[`table:number-matrix-${axis}-spanned`], 10)
        );
        if (columns || rows) {
          const last = `${colCache.n2l(Math.min(MAX_COLUMN, col + (columns || 1) - 1))}${Math.min(
            MAX_ROW,
            row + (rows || 1) - 1
          )}`;
          const first = `${colCache.n2l(col)}${row}`;
          value.shareType = 'array';
          value.ref = last === first ? first : `${first}:${last}`;
        }
      }
    }
    if (text.links.length) {
      if (text.links.length > 1) this.warn('hyperlinks');
      const hyperlink = this._link(text.links[0]);
      if (formula === undefined) {
        // as it is in an .xlsx, a number stays one
        const isText = value === null || typeof value === 'string';
        value = {text: isText ? `${text.text}` : value, hyperlink};
        const title = titleOf(item);
        if (title) value.tooltip = title;
      } else value.hyperlink = hyperlink;
    }
    result.value = value;
    return result;
  }

  _spanFont(names, cell) {
    const key = `${names.join('\n')}`;
    if (!cell.spans) cell.spans = new Map();
    if (!cell.spans.has(key)) {
      const fonts = names.map(name => this.styles.spanOf(name, cell)).filter(Boolean);
      cell.spans.set(key, fonts.length ? Object.assign({}, ...fonts) : undefined);
    }
    return cell.spans.get(key);
  }

  // `result` gets a format if the value needs one
  _value(kind, attributes, {text, richText}, {numFmt}, result) {
    const {date1904} = this;
    const dated = (serial, usual) => {
      if (serial === undefined) return text || null;
      const isDate = utils.isDateFmt(numFmt);
      if (!isDate) result.numFmt = usual;
      return utils.excelToDate(serial, date1904);
    };
    switch (kind) {
      case 'float':
      case 'percentage':
      case 'currency': {
        const number = parseFloat(attributes['office:value']);
        if (Number.isNaN(number)) return text || null;
        return numFmt && utils.isDateFmt(numFmt) ? utils.excelToDate(number, date1904) : number;
      }
      case 'date': {
        const serial = dayOf(attributes['office:date-value'], date1904);
        // Excel has no days before this one
        return serial < 0 ? text : dated(serial, Styles.usualFormat('date'));
      }
      case 'time':
        return dated(timeOf(attributes['office:time-value']), Styles.usualFormat('time'));
      case 'boolean':
        return isTrue(attributes['office:boolean-value']);
      case 'error':
        return errorOf(text);
      default: {
        if (richText) return {richText};
        const own = attributes['office:string-value'];
        if (kind === undefined && !text && own === undefined) return null;
        return text || own || '';
      }
    }
  }

  _formula(text) {
    if (text === undefined) return undefined;
    // a column can have the same formula thousands of times, but almost always about other cells
    try {
      return toExcel(text, this.rename);
    } catch (error) {
      if (!(error instanceof UnknownFormula)) throw error;
      this.warn('formulas');
      return undefined;
    }
  }

  // #Data.A1 is #Data!A1
  _link(link) {
    // the file itself is the first folder
    if (link[0] !== '#') return link.replace(/^\.\.\//, '');
    try {
      const place = decodeURIComponent(link.slice(1));
      const sheet = place.replace(/^\$/, '');
      if (this.names.has(sheet)) return `#${excelSheet(this.rename(sheet))}!A1`;
      if (!place.includes('.')) return link;
      return `#${toExcel(`of:=[${place}]`, this.rename)}`;
    } catch (error) {
      if (error instanceof UnknownFormula || error instanceof URIError) return link;
      throw error;
    }
  }

  _note(item) {
    const usual = this.styles.cellOf(undefined);
    const {text, richText} = readText(item, names => this._spanFont(names, usual));
    const note = {texts: richText || [{text}]};
    const creator = childOf(item, 'dc:creator');
    if (creator && textOf(creator)) note.author = textOf(creator);
    if (isTrue(item.attributes['office:display'])) note.visible = true;
    return {type: 'note', note};
  }

  // ===========================================================================================
  // Pictures

  _shape(item, place) {
    if (item.name === 'draw:a' || item.name === 'draw:g') {
      const own = item.children.filter(child => child.name && child.name.startsWith('draw:'));
      if (item.name === 'draw:a' && own.length === 1) {
        this._shape(own[0], place, item.attributes['xlink:href']);
        return;
      }
    }
    if (item.name === 'draw:control') {
      this.warn('controls');
      return;
    }
    if (item.name !== 'draw:frame') {
      if (!NO_SHAPE.includes(item.name)) this.warn('shapes');
      return;
    }
    if (item.children.some(({name}) => /^draw:(?:object|object-ole|applet|plugin)$/.test(name))) {
      this.warn(childOf(item, 'draw:object') ? 'charts' : 'objects');
      return;
    }
    // an .svg has the same picture as a .png after it
    const images = childrenOf(item, 'draw:image');
    const found = images.map(image => this._pictureOf(image)).find(Boolean);
    if (!found) {
      this.warn(images.length ? 'images' : 'shapes');
      return;
    }
    const {attributes} = item;
    this.shapes.push({
      id: found,
      place,
      x: toEmu(attributes['svg:x']),
      y: toEmu(attributes['svg:y']),
      ext: {
        width: round(toPixels(attributes['svg:width']) || 1, 2),
        height: round(toPixels(attributes['svg:height']) || 1, 2),
      },
      isLost: attributes['draw:transform'] !== undefined,
    });
  }

  _pictureOf({attributes}) {
    const link = attributes['xlink:href'] || '';
    const extension = PICTURES[(/\.([a-z]+)$/i.exec(link) || ['', ''])[1].toLowerCase()];
    return extension && this.picture(link.replace(/^\.\//, ''), extension);
  }

  _addPictures() {
    const {sheet, shapes} = this;
    if (!shapes.length) return;
    const sizes = new SheetSizes(sheet);
    shapes.forEach(({id, place, x, y, ext}) => {
      const tl = place
        ? {
            nativeCol: place.col - 1,
            nativeColOff: Math.max(0, x),
            nativeRow: place.row - 1,
            nativeRowOff: Math.max(0, y),
          }
        : placeAt(sizes, x, y);
      sheet.addImage(id.number, {tl, ext, editAs: place ? 'oneCell' : 'absolute'});
    });
  }

  // ===========================================================================================
  // After the last row

  _end(item) {
    const {sheet, titles, workbook} = this;
    const {attributes} = item;
    // it was not in a cell
    const shapes = childOf(item, 'table:shapes');
    if (shapes) shapes.children.forEach(child => child.name && this._shape(child));
    this.merges.forEach(({top, left, bottom, right}) => {
      this._spend(Math.min(10000, (bottom - top + 1) * (right - left + 1)));
      if (sheet._mergeIndex.find({top, left, bottom, right})) return;
      sheet.mergeCellsWithoutStyle(top, left, bottom, right);
    });
    this._addPictures();
    if (titles[HEADERS[0]])
      sheet.pageSetup.printTitlesRow = `${titles[HEADERS[0]].first}:${titles[HEADERS[0]].last}`;
    if (titles[HEADERS[1]]) {
      const {first, last} = titles[HEADERS[1]];
      sheet.pageSetup.printTitlesColumn = `${colCache.n2l(first)}:${colCache.n2l(last)}`;
    }
    const ranges = attributes['table:print-ranges'];
    const area = ranges && printAreaOf(ranges, this.rename);
    if (area) sheet.pageSetup.printArea = area;
    if (isTrue(attributes['table:protected'])) this._protect(item);

    const formats = childOf(item, 'calcext:conditional-formats');
    if (formats) this.rules.addFormats(sheet, childrenOf(formats, 'calcext:conditional-format'));
    else this.rules.addMaps(sheet, this.maps);
    this.rules.addValidations(sheet, this.validations);
    childrenOf(childOf(item, 'office:forms'), 'form:form').forEach(form => {
      if (form.children.some(({name}) => name && name !== 'form:properties')) this.warn('controls');
    });
    if (childOf(item, 'table:scenario')) this.warn('scenarios');
    if (childOf(item, 'calcext:sparkline-groups')) this.warn('sparklines');
    const names = childOf(item, 'table:named-expressions');
    if (names)
      this.localNames = [
        ...(this.localNames || []),
        {sheet, names, index: workbook.worksheets.indexOf(sheet)},
      ];
  }

  _protect(item) {
    const options =
      childOf(item, 'loext:table-protection') || childOf(item, 'table:table-protection');
    const may = name =>
      !!options &&
      ['loext', 'table'].some(prefix => isTrue(options.attributes[`${prefix}:${name}`]));
    const protection = {sheet: true};
    if (options) {
      if (!may('select-protected-cells')) protection.selectLockedCells = false;
      if (!may('select-unprotected-cells')) protection.selectUnlockedCells = false;
    }
    const others = {
      'insert-columns': 'insertColumns',
      'insert-rows': 'insertRows',
      'delete-columns': 'deleteColumns',
      'delete-rows': 'deleteRows',
      'use-autofilter': 'autoFilter',
      'use-pivot': 'pivotTables',
    };
    Object.keys(others).forEach(name => {
      if (may(name)) protection[others[name]] = true;
    });
    this.sheet.sheetProtection = protection;
    if (item.attributes['table:protection-key']) this.warn('protection');
  }
}

// what the first link of a cell shows under the mouse
const titleOf = ({children}) => {
  for (const child of children) {
    if (typeof child !== 'string') {
      const title =
        child.name === 'text:a' ? child.attributes['office:title'] || '' : titleOf(child);
      if (title !== undefined) return title;
    }
  }
  return undefined;
};

// the cell at a point of a sheet
const placeAt = (sizes, x, y) => {
  const [col, row] = [
    [sizes.columns, x],
    [sizes.rows, y],
  ].map(([axis, at]) => axis.at(Math.max(0, at)));
  return {
    nativeCol: col.index,
    nativeColOff: col.offset,
    nativeRow: row.index,
    nativeRowOff: row.offset,
  };
};

module.exports = {Body, errorOf};
