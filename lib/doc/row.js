'use strict';

const Enums = require('./enums');
const colCache = require('../utils/col-cache');
const Cell = require('./cell');
const Column = require('./column');

const {toPlain, fromPlain, sharedStyle, changeShared, isEmptyStyle, EMPTY_STYLE, SharedStyle, FileStyle} = Cell;

// A slot is undefined (no cell), a plain value (see toPlain in cell.js) or a Cell.
// Plain values become Cells when somebody asks for the cell. While a slot holds a plain value,
// its style is in `_styles`.
class Row {
  constructor(worksheet, number) {
    this._worksheet = worksheet;
    this._number = number;
    this._slots = [];
    this._styles = [];
    this.style = {};
    this._outlineLevel = 0;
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
  }

  // the Cell of a slot that is not undefined
  _cellAt(index) {
    const slot = this._slots[index];
    if (slot instanceof Cell) return slot;
    // the column was there when the value came. If the user took it away, it does not come back
    const {_columns: columns} = this._worksheet;
    const column = (columns && columns[index]) || new Column(this._worksheet, index + 1, false);
    const cell = new Cell(this, column, undefined, slot, this._styles[index]);
    this._slots[index] = cell;
    this._styles[index] = undefined;
    return cell;
  }

  // makes room for the columns 1 to `count` at once: an array that grows leaves garbage behind
  _reserve(count) {
    this._slots = new Array(count).fill(undefined);
    this._styles = new Array(count).fill(undefined);
  }

  // leaves out the last columns without a cell
  _trim() {
    const slots = this._slots;
    let n = slots.length;
    while (n > 0 && slots[n - 1] === undefined) n--;
    slots.length = n;
  }

  _setPlain(colNumber, value, style) {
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
    return isEmptyStyle(this.style) && isEmptyStyle(column.style) ? EMPTY_STYLE : sharedStyle(this, column);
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
    const offset = value.hasOwnProperty('0') ? 0 : -1;
    const n = value.length;
    if (!(this._number > 0 && this._number % 1 === 0 && n + offset <= 16384)) return false;
    const slots = new Array(Math.max(n + offset, 0));
    const styles = new Array(slots.length);
    this._slots = slots;
    this._styles = styles;
    const worksheet = this._worksheet;
    const isRowEmpty = isEmptyStyle(this.style);
    for (let index = 0; index < slots.length; index++) {
      const item = value[index - offset];
      const plain = typeof item === 'string' || typeof item === 'number' ? item : toPlain(item);
      slots[index] = plain;
      if (plain !== undefined) {
        const column = worksheet.getColumn(index + 1);
        styles[index] = isRowEmpty && isEmptyStyle(column.style) ? EMPTY_STYLE : sharedStyle(this, column);
      } else {
        styles[index] = undefined;
        if (item !== undefined) this.getCell(index + 1).value = item;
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
    delete this.style;
  }

  findCell(colNumber) {
    return this._slots[colNumber - 1] === undefined ? undefined : this._cellAt(colNumber - 1);
  }

  // given {address, row, col}, find or create new cell
  getCellEx(address) {
    if (this._slots[address.col - 1] !== undefined) {
      return this._cellAt(address.col - 1);
    }
    const column = this._worksheet.getColumn(address.col);
    const cell = new Cell(this, column, address.address);
    this._slots[address.col - 1] = cell;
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
    return this.getCellEx({
      address: colCache.encodeAddress(this._number, col),
      row: this._number,
      col,
    });
  }

  // remove cell(s) and shift all higher cells down by count
  splice(start, count, ...inserts) {
    const nKeep = start + count;
    const nExpand = inserts.length - count;
    const cells = this._cells;
    const nEnd = cells.length;
    let i;
    let cSrc;
    let cDst;

    if (nExpand < 0) {
      // remove cells
      for (i = start + inserts.length; i <= nEnd; i++) {
        cDst = cells[i - 1];
        cSrc = cells[i - nExpand - 1];
        if (cSrc) {
          cDst = this.getCell(i);
          cDst.value = cSrc.value;
          cDst.style = cSrc.style;
          // eslint-disable-next-line no-underscore-dangle
          cDst._comment = cSrc._comment;
        } else if (cDst) {
          cDst.value = null;
          cDst.style = {};
          // eslint-disable-next-line no-underscore-dangle
          cDst._comment = undefined;
        }
      }
    } else if (nExpand > 0) {
      // insert new cells
      for (i = nEnd; i >= nKeep; i--) {
        cSrc = cells[i - 1];
        if (cSrc) {
          cDst = this.getCell(i + nExpand);
          cDst.value = cSrc.value;
          cDst.style = cSrc.style;
          // eslint-disable-next-line no-underscore-dangle
          cDst._comment = cSrc._comment;
        } else {
          cells[i + nExpand - 1] = undefined;
        }
      }
    }

    // now add the new values
    for (i = 0; i < inserts.length; i++) {
      cDst = this.getCell(start + i);
      cDst.value = inserts[i];
      cDst.style = {};
      // eslint-disable-next-line no-underscore-dangle
      cDst._comment = undefined;
    }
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
      if (this._isFilled(i)) {
        const slot = slots[i];
        values[i + 1] = slot instanceof Cell ? slot.value : fromPlain(slot);
      }
    }
    return values;
  }

  // set the values by contiguous or sparse array, or by key'd object literal
  set values(value) {
    // this operation is not additive - any prior cells are removed
    if (value instanceof Array && this._setArray(value)) return;
    this._cells = [];
    if (!value) {
      // empty row
    } else if (value instanceof Array) {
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
    let max = 0;
    for (let i = 0; i < this._slots.length; i++) {
      if (this._isFilled(i)) {
        if (!min) min = i + 1;
        max = i + 1;
      }
    }
    return min > 0
      ? {
          min,
          max,
        }
      : null;
  }

  // =========================================================================
  // styles
  _applyStyle(name, value) {
    if (this.style instanceof FileStyle) this.style = {...this.style};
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
    if (style instanceof SharedStyle || style instanceof FileStyle) {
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

    return this.height || cells.length
      ? {
          cells,
          number: this.number,
          min,
          max,
          height: this.height,
          style: this.style,
          hidden: this.hidden,
          outlineLevel: this.outlineLevel,
          collapsed: this.collapsed,
        }
      : null;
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
          // special case - don't add this types
          break;
        default: {
          let address;
          if (cellModel.address) {
            address = colCache.decodeAddress(cellModel.address);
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
    this.outlineLevel = value.outlineLevel || 0;

    this.style = (value.style && JSON.parse(JSON.stringify(value.style))) || {};
  }
}

module.exports = Row;
