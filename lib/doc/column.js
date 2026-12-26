'use strict';

const _ = require('../utils/under-dash');

const Enums = require('./enums');
const colCache = require('../utils/col-cache');
const {isFileStyle, NAMED, isEmptyStyle, partOfLine, cloneStyle} = require('./cell');

const DEFAULT_COLUMN_WIDTH = 9;
const MAX_COLUMN = 16384;

// Column defines the column properties for 1 column.
// This includes header rows, widths, key, (style), etc.
// Worksheet will condense the columns as appropriate during serialization
class Column {
  constructor(worksheet, number, defn) {
    this._worksheet = worksheet;
    this._number = number;
    if (defn !== false) {
      // sometimes defn will follow
      this.defn = defn;
    }
  }

  get number() {
    return this._number;
  }

  get worksheet() {
    return this._worksheet;
  }

  get letter() {
    return colCache.n2l(this._number);
  }

  // A definition without a width gives one to the user, but the file does not need it
  get width() {
    return this._width === undefined ? this._defaultWidth : this._width;
  }

  set width(value) {
    this._width = value;
    this._defaultWidth = undefined;
  }

  get isCustomWidth() {
    return this._width !== undefined;
  }

  // the width of the columns that have none of their own
  get _sheetWidth() {
    const {properties} = this._worksheet;
    return (properties && properties.defaultColWidth) || DEFAULT_COLUMN_WIDTH;
  }

  get defn() {
    return {
      header: this._header,
      key: this.key,
      width: this.width,
      style: this.style,
      hidden: this.hidden,
      outlineLevel: this.outlineLevel,
    };
  }

  set defn(value) {
    if (value) {
      this.key = value.key;
      this.width = value.width;
      if (value.width === undefined) this._defaultWidth = DEFAULT_COLUMN_WIDTH;
      this.outlineLevel = value.outlineLevel;
      if (value.style) {
        this.style = value.style;
      } else {
        this.style = {};
      }

      // headers must be set after style
      this.header = value.header;
      this._hidden = !!value.hidden;
    } else {
      delete this._header;
      delete this._key;
      this.width = undefined;
      this.style = {};
      this.outlineLevel = 0;
    }
  }

  // takes all that the other column has, but not its number
  _takeFrom(other) {
    const {_key: key} = other;
    this._header = other._header;
    this._key = key;
    this._width = other._width;
    this._defaultWidth = other._defaultWidth;
    this.style = other.style;
    this._cellStyle = other._cellStyle;
    this._hidden = other._hidden;
    this._outlineLevel = other._outlineLevel;
    this._fileOutline = other._fileOutline;
    if (key && this._worksheet.getColumnKey(key) === other) this._worksheet.setColumnKey(key, this);
    other._key = undefined;
    other._clear();
  }

  _clear() {
    this.key = undefined;
    this._header = undefined;
    this.width = undefined;
    this.style = {};
    this._cellStyle = undefined;
    this._hidden = undefined;
    this._outlineLevel = 0;
    this._fileOutline = undefined;
  }

  get headers() {
    return Array.isArray(this._header) ? this._header : [this._header];
  }

  get header() {
    return this._header;
  }

  set header(value) {
    if (value !== undefined) {
      this._header = value;
      this.headers.forEach((text, index) => {
        this._worksheet.getCell(index + 1, this.number).value = text;
      });
    } else {
      this._header = undefined;
    }
  }

  get key() {
    return this._key;
  }

  set key(value) {
    const column = this._key && this._worksheet.getColumnKey(this._key);
    if (column === this) {
      this._worksheet.deleteColumnKey(this._key);
    }

    this._key = value;
    if (value) {
      this._worksheet.setColumnKey(this._key, this);
    }
  }

  get hidden() {
    return !!this._hidden;
  }

  set hidden(value) {
    this._hidden = value;
  }

  get outlineLevel() {
    return this._outlineLevel || 0;
  }

  set outlineLevel(value) {
    this._outlineLevel = value;
  }

  get collapsed() {
    return !!(
      this._outlineLevel && this._outlineLevel >= this._worksheet.properties.outlineLevelCol
    );
  }

  // What the file says of this one, or of its group: `collapsed` is on the column after a group.
  // ExcelJS makes it up from the levels, so that is for the levels that the user gave
  get _isCollapsed() {
    const {_fileOutline: own} = this;
    return own && own.level === this.outlineLevel ? own.collapsed : this.collapsed;
  }

  _setOutline(level, collapsed) {
    this.outlineLevel = level || 0;
    this._fileOutline = level || collapsed ? {level: level || 0, collapsed: !!collapsed} : undefined;
  }

  toString() {
    return JSON.stringify({
      key: this.key,
      width: this.width,
      headers: this.headers.length ? this.headers : undefined,
    });
  }

  equivalentTo(other) {
    return (
      this.width === other.width &&
      this.hidden === other.hidden &&
      this.outlineLevel === other.outlineLevel &&
      this._isCollapsed === !!('_isCollapsed' in other ? other._isCollapsed : other.collapsed) &&
      _.isEqual(this.style, other.style) &&
      (this.style || {})[NAMED] === (other.style || {})[NAMED]
    );
  }

  get isDefault() {
    if (this.isCustomWidth) {
      return false;
    }
    if (this.hidden) {
      return false;
    }
    if (this.outlineLevel || this._isCollapsed) {
      return false;
    }
    return isEmptyStyle(this.style);
  }

  get headerCount() {
    return this.headers.length;
  }

  eachCell(options, iteratee) {
    const colNumber = this.number;
    if (!iteratee) {
      iteratee = options;
      options = null;
    }
    this._worksheet.eachRow(options, (row, rowNumber) => {
      iteratee(row.getCell(colNumber), rowNumber);
    });
  }

  get values() {
    const v = [];
    this.eachCell((cell, rowNumber) => {
      if (cell && cell.type !== Enums.ValueType.Null) {
        v[rowNumber] = cell.value;
      }
    });
    return v;
  }

  set values(v) {
    if (!v) {
      return;
    }
    const colNumber = this.number;
    let offset = 0;
    if (v.hasOwnProperty('0')) {
      // assume contiguous array, start at row 1
      offset = 1;
    }
    v.forEach((value, index) => {
      this._worksheet.getCell(index + offset, colNumber).value = value;
    });
  }

  // =========================================================================
  // styles
  _applyStyle(name, value) {
    if (isFileStyle(this.style)) this.style = {...this.style};
    this.style[name] = value;
    const index = this.number - 1;
    this._worksheet.eachRow(row => {
      if (row._slots[index] === undefined) row.getCell(this.number);
      row._applyCellStyle(index, name, value);
    });
    return value;
  }

  // The font... of the column, to change it. As in ExcelJS, the cells of the column that have the same one
  // change with it
  _partOf(name) {
    const before = this.style[name];
    const part = partOfLine(this, name);
    if (part !== before) {
      const index = this.number - 1;
      this._worksheet.eachRow(row => {
        if (row._slots[index] !== undefined) row._replaceInStyle(index, name, before, part);
      });
    }
    return part;
  }

  get numFmt() {
    return this.style.numFmt;
  }

  set numFmt(value) {
    this._applyStyle('numFmt', value);
  }

  get font() {
    return this._partOf('font');
  }

  set font(value) {
    this._applyStyle('font', value);
  }

  get alignment() {
    return this._partOf('alignment');
  }

  set alignment(value) {
    this._applyStyle('alignment', value);
  }

  get protection() {
    return this._partOf('protection');
  }

  set protection(value) {
    this._applyStyle('protection', value);
  }

  get border() {
    return this._partOf('border');
  }

  set border(value) {
    this._applyStyle('border', value);
  }

  get fill() {
    return this._partOf('fill');
  }

  set fill(value) {
    this._applyStyle('fill', value);
  }

  get quotePrefix() {
    return this.style.quotePrefix;
  }

  set quotePrefix(value) {
    this._applyStyle('quotePrefix', value);
  }

  // =============================================================================
  // static functions

  // An empty `worksheet.columns`. As with `worksheet.columns = [...]`, a definition that the user
  // pushes becomes a Column
  static createList(worksheet) {
    const columns = [];
    Object.defineProperty(columns, 'push', {
      value(...items) {
        items.forEach(item => {
          const isColumn = item instanceof Column;
          const column = isColumn ? item : new Column(worksheet, this.length + 1, false);
          this[this.length] = column;
          if (!isColumn) column.defn = item;
        });
        return this.length;
      },
      configurable: true,
      writable: true,
    });
    return columns;
  }

  static toModel(columns) {
    // Convert array of Column into compressed list cols
    const cols = [];
    let col = null;
    if (columns) {
      columns.forEach((column, index) => {
        if (column.isDefault) {
          if (col) {
            col = null;
          }
        } else if (!col || !column.equivalentTo(col)) {
          col = {
            min: index + 1,
            max: index + 1,
            width: column.isCustomWidth ? column.width : column._sheetWidth,
            style: column.style,
            isCustomWidth: column.isCustomWidth,
            hidden: column.hidden,
            outlineLevel: column.outlineLevel,
            collapsed: column._isCollapsed,
          };
          cols.push(col);
        } else {
          col.max = index + 1;
        }
      });
    }
    return cols.length ? cols : undefined;
  }

  static fromModel(worksheet, cols) {
    cols = cols || [];
    const columns = Column.createList(worksheet);
    let count = 1;
    let index = 0;
    /**
     * sort cols by min
     * If it is not sorted, the subsequent column configuration will be overwritten
     * */
    cols = cols.sort(function(pre, next)  {
      return pre.min - next.min;
    });
    while (index < cols.length) {
      const col = cols[index++];
      // a file can say any number, and each column takes memory
      if (col.min > MAX_COLUMN) break;
      while (count < col.min) {
        columns.push(new Column(worksheet, count++));
      }
      while (count <= col.max && count <= MAX_COLUMN) {
        const column = new Column(worksheet, count++, col);
        column._setOutline(col.outlineLevel, col.collapsed);
        if (isFileStyle(column.style) && worksheet.workbook.ownStyles) column.style = cloneStyle(column.style);
        columns.push(column);
      }
    }
    return columns.length ? columns : null;
  }
}

module.exports = Column;
