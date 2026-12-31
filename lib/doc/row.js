'use strict';

const Enums = require('./enums');
const colCache = require('../utils/col-cache');
const {hide} = require('../utils/utils');
const Cell = require('./cell');
const Column = require('./column');

const {toPlain, fromPlain, sharedStyle, changeShared, isEmptyStyle, EMPTY_STYLE, SharedStyle, isFileStyle} = Cell;

// What `_styles` of a row is if none of its cells has a style. All these rows have the same array: one for each took as
// much memory as the array of the values
let noStyles = [];
const noStylesFor = count => {
  if (count > noStyles.length) noStyles = new Array(count).fill(EMPTY_STYLE);
  return noStyles;
};

// A slot is undefined (no cell), a plain value (see toPlain in cell.js) or a Cell.
// Plain values become Cells when somebody asks for the cell. While a slot holds a plain value,
// its style is in `_styles`.
class Row {
  constructor(worksheet, number) {
    this._worksheet = worksheet;
    this._number = number;
    this._slots = [];
    this._styles = noStyles;
    // true if other rows can have the same array. See `_ownStyles`
    this._sharesStyles = true;
    this._style = undefined; // see `style`
    this._outlineLevel = 0;
    if (worksheet && worksheet.workbook && worksheet.workbook.ownStyles) this._Cell = require('./own-cell').OwnCell;
  }

  // Most rows have none, and an object for each of them took as much memory as its numbers. So it is made when somebody
  // asks for it, and from then on it is always the same one. Here `_style` tells if there is one
  get style() {
    if (this._style === undefined) this._style = {};
    return this._style;
  }

  set style(value) {
    this._style = value;
  }

  // the style that a file gives
  _setFileStyle(style) {
    this.style = this._Cell === Cell ? style : require('./own-cell').ownStyle(style);
  }

  // all the cells as Cell objects. This is the live array
  get _cells() {
    const slots = this._slots;
    for (let i = 0; i < slots.length; i++) {
      if (slots[i] !== undefined) this._cellAt(i);
    }
    return slots;
  }

  set _cells(value) {
    this._slots = value;
    this._styles = [];
    this._sharesStyles = false;
  }

  // the Cell of a slot that is not undefined
  _cellAt(index) {
    const slot = this._slots[index];
    if (slot instanceof Cell) return slot;
    // the column was there when the value came. If the user took it away, it does not come back
    const {_columns: columns} = this._worksheet;
    const column = (columns && columns[index]) || new Column(this._worksheet, index + 1, false);
    const cell = new this._Cell(this, column, undefined, slot, this._styles[index]);
    this._slots[index] = cell;
    return cell;
  }

  // makes room for the columns 1 to `count` at once: an array that grows leaves garbage behind
  // `isFull`: all of them get a value now, so nobody has to fill the holes
  _reserve(count, isFull) {
    const slots = new Array(count);
    const styles = new Array(count);
    if (!isFull) {
      slots.fill(undefined);
      styles.fill(undefined);
    }
    this._slots = slots;
    this._styles = styles;
    this._sharesStyles = false;
  }

  // The same for a row of a file. Most of these have the styles of the row before, so they have its array
  _reserveLike(count, styles) {
    this._slots = new Array(count).fill(undefined);
    this._styles = styles;
    this._sharesStyles = true;
  }

  // must come before any change of `_styles`
  _ownStyles() {
    if (this._sharesStyles) {
      const {_styles: styles, _slots: slots} = this;
      // The other row can be a lot wider. With fewer columns the rest is filled now: an array that grows gets room
      // for 17 at least
      if (styles.length < slots.length) {
        this._styles = new Array(slots.length).fill(undefined);
        for (let i = 0; i < styles.length; i++) this._styles[i] = styles[i];
      } else {
        this._styles = styles.slice(0, slots.length);
      }
      this._sharesStyles = false;
    }
  }

  // leaves out the last columns without a cell
  _trim() {
    const slots = this._slots;
    let n = slots.length;
    while (n > 0 && slots[n - 1] === undefined) n--;
    // even the same length takes time
    if (n !== slots.length) slots.length = n;
  }

  // `_setPlain` after `_reserveLike`
  _setLike(colNumber, value, style) {
    const index = colNumber - 1;
    if (index < this._slots.length && this._styles[index] === style) this._slots[index] = value;
    else this._setPlain(colNumber, value, style);
  }

  _setPlain(colNumber, value, style) {
    if (this._sharesStyles) this._ownStyles();
    const slots = this._slots;
    const styles = this._styles;
    const index = colNumber - 1;
    // no holes: they make arrays slow
    while (slots.length < index) slots.push(undefined);
    while (styles.length < index) styles.push(undefined);
    slots[index] = value;
    styles[index] = style;
  }

  // the style that a new cell gets
  _styleFor(colNumber) {
    const column = this._worksheet.getColumn(colNumber);
    return isEmptyStyle(this._style) && isEmptyStyle(column.style) ? EMPTY_STYLE : sharedStyle(this, column);
  }

  // set the value of a cell that does not exist yet
  _setNew(colNumber, value) {
    const plain = toPlain(value);
    // encodeAddress knows what to say about a bad address
    if (plain !== undefined && this._number > 0 && this._number % 1 === 0 && colNumber <= 16384) {
      this._setPlain(colNumber, plain, sharedStyle(this, this._worksheet.getColumn(colNumber)));
    } else {
      this.getCellEx({
        address: colCache.encodeAddress(this._number, colNumber),
        row: this._number,
        col: colNumber,
      }).value = value;
    }
  }

  // The same as `_setNew` for each value of an array. Most rows come this way, so this does only
  // once what is the same for all of them. Gives false, and does nothing, for a bad address
  _setArray(value) {
    // contiguous array - start at column 1
    const offset = value[0] !== undefined || value.hasOwnProperty('0') ? 0 : -1;
    const n = value.length;
    if (!(this._number > 0 && this._number % 1 === 0 && n + offset <= 16384)) return false;
    const slots = new Array(Math.max(n + offset, 0));
    this._slots = slots;
    this._styles = noStylesFor(slots.length);
    this._sharesStyles = true;
    const worksheet = this._worksheet;
    const isRowEmpty = isEmptyStyle(this._style);
    // all the columns up to the last one that is there now
    const columns = worksheet._columns;
    for (let index = 0; index < slots.length; index++) {
      const item = value[index - offset];
      const plain = typeof item === 'string' || typeof item === 'number' ? item : toPlain(item);
      slots[index] = plain;
      if (plain !== undefined) {
        const column = (columns && columns[index]) || worksheet.getColumn(index + 1);
        if (!isRowEmpty || !isEmptyStyle(column.style)) {
          if (this._sharesStyles) this._ownStyles();
          this._styles[index] = sharedStyle(this, column);
        }
      } else if (item !== undefined) {
        this.getCell(index + 1).value = item;
      }
    }
    this._trim();
    return true;
  }

  // return the row number
  get number() {
    return this._number;
  }

  get worksheet() {
    return this._worksheet;
  }

  // Inform Streaming Writer that this row (and all rows before it) are complete
  // and ready to write. Has no effect on Worksheet document
  commit() {
    return this._worksheet._commitRow(this); // eslint-disable-line no-underscore-dangle
  }

  // helps GC by breaking cyclic references
  destroy() {
    delete this._worksheet;
    delete this._slots;
    delete this._styles;
    delete this._style;
  }

  findCell(colNumber) {
    return this._slots[colNumber - 1] === undefined ? undefined : this._cellAt(colNumber - 1);
  }

  // given {address, row, col}, find or create new cell
  getCellEx(address) {
    return this._cellFor(address.col, address.address);
  }

  _cellFor(col, address) {
    if (this._slots[col - 1] !== undefined) return this._cellAt(col - 1);
    return this._putNew(col, new this._Cell(this, this._worksheet.getColumn(col), address));
  }

  _putNew(colNumber, cell) {
    this._slots[colNumber - 1] = cell;
    if (this._worksheet._wideMerges) this._worksheet._joinWideMerge(cell);
    return cell;
  }

  // get cell by key, letter or column number
  getCell(col) {
    if (typeof col === 'string') {
      // is it a key?
      const column = this._worksheet.getColumnKey(col);
      if (column) {
        col = column.number;
      } else {
        col = colCache.l2n(col);
      }
    }
    if (this._slots[col - 1] !== undefined) {
      return this._cellAt(col - 1);
    }
    const {_number: number} = this;
    if (number > 0 && number % 1 === 0 && col > 0 && col <= 16384 && col % 1 === 0) {
      // the address is right, and the cell makes it when somebody asks for it
      const column = this._worksheet.getColumn(col);
      return this._putNew(col, new this._Cell(this, column, undefined, null, sharedStyle(this, column)));
    }
    return this.getCellEx({
      address: colCache.encodeAddress(this._number, col),
      row: this._number,
      col,
    });
  }

  // calls back with each Cell that has a formula and is not a plain value
  _eachFormula(callback) {
    const slots = this._slots;
    for (let i = 0; i < slots.length; i++) {
      const slot = slots[i];
      if (!(slot instanceof Cell) || slot._val === undefined) continue;
      const {type, model} = slot._val;
      // a cell with a link can have one too
      const hasFormula = type === Enums.ValueType.Hyperlink && (model.formula || model.sharedFormula);
      if (hasFormula || type === Enums.ValueType.Formula) callback(slot);
    }
  }

  // the merged cells between two columns have another first cell now
  _setMaster(left, right, address) {
    const slots = this._slots;
    const last = Math.min(right, slots.length);
    for (let i = left - 1; i < last; i++) {
      const slot = slots[i];
      if (slot instanceof Cell && slot._val !== undefined && slot._val.type === Enums.ValueType.Merge) {
        slot._val.model.master = address;
      }
    }
  }

  // gives this place to a Cell that was somewhere else
  _put(colNumber, cell) {
    this._setPlain(colNumber, cell, undefined);
    cell._moveTo(this, this._worksheet.getColumn(colNumber));
  }

  // Takes all that the other row has, but not its number. The other one must get something else, or be empty
  _takeFrom(other) {
    this._slots = other._slots;
    this._styles = other._styles;
    this._sharesStyles = other._sharesStyles;
    this._style = other._style;
    this._cellStyle = other._cellStyle;
    if (other.height !== this.height) this.height = other.height;
    this._hidden = other._hidden;
    this._outlineLevel = other._outlineLevel;
    this._file = other._file;
    const slots = this._slots;
    for (let i = 0; i < slots.length; i++) {
      if (slots[i] instanceof Cell) slots[i]._moveTo(this, slots[i]._column);
      // ExcelJS makes the cells that are not there
      else if (slots[i] === undefined) this._setPlain(i + 1, null, this._styleFor(i + 1));
    }
  }

  _clear() {
    this._slots = [];
    this._styles = [];
    this._sharesStyles = false;
    this._style = undefined;
    this._cellStyle = undefined;
    // no delete: an object that loses a property is slow from then on
    if (this.height !== undefined) this.height = undefined;
    this._hidden = undefined;
    this._outlineLevel = 0;
    this._file = undefined;
  }

  // remove cell(s) and shift all higher cells down by count
  splice(start, count, ...inserts) {
    const worksheet = this._worksheet;
    // a sheet that is written as a stream has none of what moves
    const finish =
      worksheet._beforeRowSplice && worksheet._beforeRowSplice(this._number, start, count, inserts.length);
    this._spliceSlots(start, count, inserts);
    if (finish) finish();
  }

  _spliceSlots(start, count, inserts) {
    this._ownStyles();
    const slots = this._slots;
    const styles = this._styles;
    const first = start - 1;
    if (inserts.length) while (slots.length < first) slots.push(undefined);
    while (styles.length < slots.length) styles.push(undefined);
    const empty = inserts.map(() => undefined);
    slots.splice(first, count, ...empty);
    styles.splice(first, count, ...empty);
    // no more columns than a sheet can have
    if (slots.length > 16384) slots.length = 16384;
    if (inserts.length !== count) {
      for (let i = first + inserts.length; i < slots.length; i++) {
        if (slots[i] instanceof Cell) slots[i]._moveTo(this, this._worksheet.getColumn(i + 1));
      }
    }

    // now add the new values. They have no style, not even the one of the column
    inserts.forEach((value, i) => {
      const plain = value === undefined ? null : toPlain(value);
      if (plain !== undefined) {
        this._worksheet.getColumn(start + i);
        slots[first + i] = plain;
        styles[first + i] = EMPTY_STYLE;
      } else {
        const cell = this.getCell(start + i);
        cell.value = value;
        cell.style = {};
      }
    });
    this._trim();
  }

  // true if there is a cell with a value
  _isFilled(index) {
    const slot = this._slots[index];
    if (slot === undefined || slot === null) return false;
    return !(slot instanceof Cell) || slot.type !== Enums.ValueType.Null;
  }

  // Iterate over all non-null cells in this row
  eachCell(options, iteratee) {
    if (!iteratee) {
      iteratee = options;
      options = null;
    }
    if (options && options.includeEmpty) {
      const n = this._slots.length;
      for (let i = 1; i <= n; i++) {
        iteratee(this.getCell(i), i);
      }
    } else {
      const n = this._slots.length;
      for (let i = 0; i < n; i++) {
        if (this._isFilled(i)) {
          iteratee(this._cellAt(i), i + 1);
        }
      }
    }
  }

  // ===========================================================================
  // Page Breaks
  addPageBreak(lft, rght) {
    const ws = this._worksheet;
    const left = Math.max(0, lft - 1) || 0;
    const right = Math.max(0, rght - 1) || 16838;
    const pb = {
      id: this._number,
      max: right,
      man: 1,
    };
    if (left) pb.min = left;

    ws.rowBreaks.push(pb);
  }

  // return a sparse array of cell values
  get values() {
    const values = [];
    const slots = this._slots;
    for (let i = 0; i < slots.length; i++) {
      const slot = slots[i];
      // as most of them
      if (typeof slot === 'string' || typeof slot === 'number') {
        values[i + 1] = slot;
      } else if (this._isFilled(i)) {
        values[i + 1] = slot instanceof Cell ? slot.value : fromPlain(slot);
      }
    }
    return values;
  }

  // set the values by contiguous or sparse array, or by key'd object literal
  set values(value) {
    // this operation is not additive - any prior cells are removed
    if (this._slots.length && this._worksheet._hasSharedFormulas) this._releaseFormulas();
    if (!Array.isArray(value) || !this._setArray(value)) this._setValues(value);
  }

  // These two are not in `values`: the engines of JavaScript make an object for the variables that a function inside of
  // another one has, each time, also if nobody calls it. Most rows need none of them
  _releaseFormulas() {
    this._eachFormula(cell => cell._val.release());
  }

  _setValues(value) {
    this._cells = [];
    if (!value) {
      // empty row
    } else if (Array.isArray(value)) {
      let offset = 0;
      if (value.hasOwnProperty('0')) {
        // contiguous array - start at column 1
        offset = 1;
      }
      value.forEach((item, index) => {
        if (item !== undefined) {
          this._setNew(index + offset, item);
        }
      });
    } else {
      // assume object with column keys
      this._worksheet.eachColumnKey((column, key) => {
        if (value[key] !== undefined) {
          this._setNew(column.number, value[key]);
        }
      });
    }
  }

  // returns true if the row includes at least one cell with a value
  get hasValues() {
    for (let i = 0; i < this._slots.length; i++) {
      if (this._isFilled(i)) return true;
    }
    return false;
  }

  get _hasNotes() {
    return this._slots.some(slot => slot instanceof Cell && !!slot.note);
  }

  get cellCount() {
    return this._slots.length;
  }

  get actualCellCount() {
    let count = 0;
    for (let i = 0; i < this._slots.length; i++) {
      if (this._isFilled(i)) count++;
    }
    return count;
  }

  // get the min and max column number for the non-null cells in this row or null
  get dimensions() {
    let min = 0;
    let max = this._slots.length;
    while (min < max && !this._isFilled(min)) min++;
    while (max > min && !this._isFilled(max - 1)) max--;
    return max > min ? {min: min + 1, max} : null;
  }

  // =========================================================================
  // styles
  _applyStyle(name, value) {
    if (isFileStyle(this._style)) this.style = {...this.style};
    this.style[name] = value;
    for (let i = 0; i < this._slots.length; i++) {
      if (this._slots[i] !== undefined) this._applyCellStyle(i, name, value);
    }
    return value;
  }

  // set one style property of a slot that is not undefined
  _applyCellStyle(index, name, value) {
    const slot = this._slots[index];
    if (slot instanceof Cell) {
      slot[name] = value;
      return;
    }
    const style = this._styles[index];
    if (style instanceof SharedStyle || isFileStyle(style)) {
      this._ownStyles();
      this._styles[index] = changeShared(style, name, value, true);
    } else {
      style[name] = value;
    }
  }

  get numFmt() {
    return this.style.numFmt;
  }

  set numFmt(value) {
    this._applyStyle('numFmt', value);
  }

  get font() {
    return this.style.font;
  }

  set font(value) {
    this._applyStyle('font', value);
  }

  get alignment() {
    return this.style.alignment;
  }

  set alignment(value) {
    this._applyStyle('alignment', value);
  }

  get protection() {
    return this.style.protection;
  }

  set protection(value) {
    this._applyStyle('protection', value);
  }

  get border() {
    return this.style.border;
  }

  set border(value) {
    this._applyStyle('border', value);
  }

  get fill() {
    return this.style.fill;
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
      this._outlineLevel && this._outlineLevel >= this._worksheet.properties.outlineLevelRow
    );
  }

  // What the file says of this one, or of its group: `collapsed` is on the row after a group.
  // ExcelJS makes it up from the levels, so that is for the levels that the user gave
  get _isCollapsed() {
    const {_file: own} = this;
    return own && own.level === this.outlineLevel ? own.collapsed : this.collapsed;
  }

  // Excel found the height from the texts, and finds it again when they change. A height that the user gives is fixed
  get _hasAutoHeight() {
    const {_file: own} = this;
    return own !== undefined && own.height !== undefined && own.height === this.height;
  }

  // what a file says
  _setOutline(level, collapsed) {
    this.outlineLevel = level || 0;
    this._file = level || collapsed ? {level: level || 0, collapsed: !!collapsed} : undefined;
  }

  // the height that the row has now is not fixed
  _keepAuto() {
    const {_file: own} = this;
    this._file = {level: own ? own.level : 0, collapsed: own ? own.collapsed : false, height: this.height};
  }

  _copyHeight(other) {
    this.height = other.height;
    if (other._hasAutoHeight) this._keepAuto();
  }

  // true if the row is in the file even without cells
  get _isKept() {
    return !!(this.height || this._hidden || this._outlineLevel || this._isCollapsed) || !isEmptyStyle(this._style);
  }

  // =========================================================================
  get model() {
    const cells = [];
    let min = 0;
    let max = 0;
    for (let i = 0; i < this._slots.length; i++) {
      const slot = this._slots[i];
      if (slot !== undefined) {
        if (!min) min = i + 1;
        max = i + 1;
        // the live model: changes to it are changes to the cell
        cells.push(this._cellAt(i).model);
      }
    }

    if (!cells.length && !this._isKept) return null;
    const model = {
      cells,
      number: this.number,
      min,
      max,
      height: this.height,
      style: this.style,
      hidden: this.hidden,
      outlineLevel: this.outlineLevel,
      collapsed: this._isCollapsed,
    };
    if (this._hasAutoHeight) hide(model, 'customHeight', false);
    return model;
  }

  set model(value) {
    if (value.number !== this._number) {
      throw new Error('Invalid row number in model');
    }
    this._cells = [];
    let previousAddress;
    value.cells.forEach(cellModel => {
      switch (cellModel.type) {
        case Cell.Types.Merge:
          if (cellModel.covered) {
            // it is covered again when the worksheet has its merges
            const {address, style, covered} = cellModel;
            this.getCellEx(colCache.decodeAddress(address)).model = {...covered, address, style};
            break;
          }
          // special case - don't add this types. But one of another worksheet has a style of its own
          if (cellModel.style && cellModel.address && !isEmptyStyle(cellModel.style)) {
            this.getCellEx(colCache.decodeAddress(cellModel.address)).style = cellModel.style;
          }
          break;
        default: {
          let {address} = cellModel;
          if (address) {
            const place = colCache.placeOf(address);
            if (place) {
              const col = Math.floor(place / 2097152);
              previousAddress = {row: place % 2097152, col};
              this._cellFor(col, address).model = cellModel;
              break;
            }
            address = colCache.decodeAddress(address);
          } else if (previousAddress) {
            // This is a <c> element without an r attribute
            // Assume that it's the cell for the next column
            const {row} = previousAddress;
            const col = previousAddress.col + 1;
            address = {
              row,
              col,
              address: colCache.encodeAddress(row, col),
              $col$row: `$${colCache.n2l(col)}$${row}`,
            };
          }
          previousAddress = address;
          const cell = this.getCellEx(address);
          cell.model = cellModel;
          break;
        }
      }
    });

    if (value.height) {
      this.height = value.height;
    } else {
      delete this.height;
    }

    this.hidden = value.hidden;
    this._setOutline(value.outlineLevel, value.collapsed);
    if (value.customHeight === false) this._keepAuto();

    this.style = (value.style && Cell.cloneStyle(value.style)) || undefined;
  }
}

// the class of its cells. Few rows have the other one, see `ownStyles`
Row.prototype._Cell = Cell;

module.exports = Row;
