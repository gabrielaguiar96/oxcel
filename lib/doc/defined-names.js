'use strict';

const colCache = require('../utils/col-cache');
const CellMatrix = require('../utils/cell-matrix');
const {parse} = require('../utils/references');
const {spliceNameFormula} = require('../utils/splice-references');
const Range = require('./range');

const isRange = /^(?:.*!)?[$][A-Z]+[$]\d+(?::[$][A-Z]+[$]\d+)?$/;

// A name has a matrix of its cells up to this many, else its ranges as they are. A name in a small
// file can have a whole sheet
const MAX_CELLS = 10000;
// and all the names of a file together
const MAX_ALL_CELLS = 100000;

// 'S!$A:$C,S!$1:$2', and not OFFSET(S!$A$1,1,0)
const SHEETS = /^,?(?:'(?:[^']|'')+'|[^\s'"(),;!+*/^&=<>{}-]+)!$/;
const isListOfPlaces = ({texts}) => texts.slice(0, -1).every(text => SHEETS.test(text)) && !texts[texts.length - 1];

// A workbook can have a name more than once: for all the sheets, and for each sheet alone.
// An entry is {name, sheetId, matrix, formula, attributes}
//    sheetId     the id of the only sheet that knows the name, or undefined
//    matrix      the cells, or undefined if there is a formula
//    formula     what the name means if it is not a list of ranges: a constant, whole rows...
//    attributes  others of the file, like `hidden`
class DefinedNames {
  constructor() {
    this._entries = new Map();
  }

  _entry(name, sheetId) {
    return this._entries.get(sheetId === undefined ? name : `${sheetId}\n${name}`);
  }

  _addEntry(entry) {
    const {name, sheetId} = entry;
    this._entries.set(sheetId === undefined ? name : `${sheetId}\n${name}`, entry);
    return entry;
  }

  // the matrix of a name by itself, or of the last sheet that has one
  _findMatrix(name) {
    const all = this._entry(name);
    if (all) return all.matrix;
    let matrix;
    this._entries.forEach(entry => {
      if (entry.name === name && entry.matrix) ({matrix} = entry);
    });
    return matrix;
  }

  // name => matrix
  get matrixMap() {
    const map = Object.create(null);
    this._entries.forEach(({name}) => {
      const matrix = this._findMatrix(name);
      if (matrix) map[name] = matrix;
    });
    return map;
  }

  // the matrix to change. The name of the sheet comes first, as in a formula of that sheet
  getMatrix(name, sheetId) {
    const entry =
      (sheetId !== undefined && this._entry(name, sheetId)) || this._entry(name) || this._addEntry({name});
    if (!entry.matrix) {
      entry.matrix = new CellMatrix();
      entry.formula = undefined;
    }
    return entry.matrix;
  }

  _eachMatrix(callback) {
    this._entries.forEach(({name, matrix}) => {
      if (matrix) callback(matrix, name);
    });
  }

  // add a name to a cell. locStr in the form SheetName!$col$row or SheetName!$c1$r1:$c2:$r2
  add(locStr, name) {
    const location = colCache.decodeEx(locStr);
    this.addEx(location, name);
  }

  // `sheetId` is the sheet of the cell
  addEx(location, name, sheetId) {
    const matrix = this.getMatrix(name, sheetId);
    if (location.top) {
      if (new Range(location).count > MAX_CELLS) {
        matrix.addRange(location);
        return;
      }
      for (let col = location.left; col <= location.right; col++) {
        for (let row = location.top; row <= location.bottom; row++) {
          const address = {
            sheetName: location.sheetName,
            address: colCache.n2l(col) + row,
            row,
            col,
          };

          matrix.addCellEx(address);
        }
      }
    } else {
      matrix.addCellEx(location);
    }
  }

  remove(locStr, name) {
    const location = colCache.decodeEx(locStr);
    this.removeEx(location, name);
  }

  removeEx(location, name) {
    this._eachMatrix((matrix, other) => {
      if (other === name) matrix.removeCellEx(location);
    });
  }

  removeAllNames(location) {
    this._eachMatrix(matrix => {
      matrix.removeCellEx(location);
    });
  }

  forEach(callback) {
    this._eachMatrix((matrix, name) => {
      matrix.forEach(cell => {
        callback(name, cell);
      });
      matrix.ranges.forEach(range => {
        new Range(range).forEachAddress((address, row, col) => {
          callback(name, {sheetName: range.sheetName, address, row, col});
        });
      });
    });
  }

  // get all the names of a cell
  getNames(addressStr) {
    return this.getNamesEx(colCache.decodeEx(addressStr));
  }

  getNamesEx(address) {
    const names = new Set();
    this._eachMatrix((matrix, name) => {
      if (matrix.findCellEx(address)) names.add(name);
    });
    return [...names];
  }

  _explore(matrix, cell) {
    cell.mark = false;
    const {sheetName} = cell;

    const range = new Range(cell.row, cell.col, cell.row, cell.col, sheetName);
    let x;
    let y;

    // grow vertical - only one col to worry about
    function vGrow(yy, edge) {
      const c = matrix.findCellAt(sheetName, yy, cell.col);
      if (!c || !c.mark) {
        return false;
      }
      range[edge] = yy;
      c.mark = false;
      return true;
    }
    for (y = cell.row - 1; vGrow(y, 'top'); y--);
    for (y = cell.row + 1; vGrow(y, 'bottom'); y++);

    // grow horizontal - ensure all rows can grow
    function hGrow(xx, edge) {
      const cells = [];
      for (y = range.top; y <= range.bottom; y++) {
        const c = matrix.findCellAt(sheetName, y, xx);
        if (c && c.mark) {
          cells.push(c);
        } else {
          return false;
        }
      }
      range[edge] = xx;
      for (let i = 0; i < cells.length; i++) {
        cells[i].mark = false;
      }
      return true;
    }
    for (x = cell.col - 1; hGrow(x, 'left'); x--);
    for (x = cell.col + 1; hGrow(x, 'right'); x++);

    return range;
  }

  getRanges(name, matrix) {
    matrix = matrix || this._findMatrix(name);

    if (!matrix) {
      return {name, ranges: []};
    }

    // mark and sweep!
    matrix.forEach(cell => {
      cell.mark = true;
    });
    const ranges = matrix
      .map(cell => cell.mark && this._explore(matrix, cell))
      .filter(Boolean)
      .concat(matrix.ranges.map(range => new Range(range)))
      .map(range => range.$shortRange);

    return {
      name,
      ranges,
    };
  }

  normaliseMatrix(matrix, sheetName) {
    // some of the cells might have shifted on specified sheet
    // need to reassign rows, cols
    matrix.forEachInSheet(sheetName, (cell, row, col) => {
      if (cell) {
        if (cell.row !== row || cell.col !== col) {
          cell.row = row;
          cell.col = col;
          cell.address = colCache.n2l(col) + row;
        }
      }
    });
  }

  spliceRows(sheetName, start, numDelete, numInsert) {
    this._eachMatrix(matrix => {
      matrix.spliceRows(sheetName, start, numDelete, numInsert);
      this.normaliseMatrix(matrix, sheetName);
    });
  }

  spliceColumns(sheetName, start, numDelete, numInsert) {
    this._eachMatrix(matrix => {
      matrix.spliceColumns(sheetName, start, numDelete, numInsert);
      this.normaliseMatrix(matrix, sheetName);
    });
  }

  // Rows or columns came or went, see splice-references.js. The names of places always follow, and the
  // formulas that calculate something only with `withFormulas`
  splice(sheetName, change, withFormulas) {
    const {axis, start, removed, inserted} = change;
    const key = sheetName.toLowerCase();
    this._entries.forEach(entry => {
      const {matrix, formula} = entry;
      if (matrix) {
        entry.matrix = this._withRoom(matrix, sheetName, inserted);
        entry.matrix[axis === 'row' ? 'spliceRows' : 'spliceColumns'](sheetName, start, removed, inserted);
        this.normaliseMatrix(entry.matrix, sheetName);
      } else if (typeof formula === 'string') {
        if (!entry.parsed || entry.parsed.formula !== formula) {
          const parsed = parse(formula);
          entry.parsed = {formula, parsed, isList: isListOfPlaces(parsed)};
        }
        const {parsed, isList} = entry.parsed;
        const next = isList || withFormulas ? spliceNameFormula(parsed, change, key) : parsed;
        if (next !== parsed) {
          entry.formula = next.text;
          entry.parsed = {formula: entry.formula, parsed: next, isList};
        }
      }
    });
  }

  changeFormulas(change) {
    this._entries.forEach(entry => {
      if (typeof entry.formula === 'string') entry.formula = change(entry.formula);
    });
  }

  // The matrix, or one with ranges if so many new cells would make it too big
  _withRoom(matrix, sheetName, inserted) {
    const sheet = matrix.sheets[sheetName];
    if (!sheet || inserted < 100) return matrix;
    let width = 0;
    sheet.forEach(row => {
      if (row) width = Math.max(width, row.length);
    });
    if (inserted * Math.max(width, sheet.length) <= MAX_CELLS) return matrix;
    const next = new CellMatrix();
    this.getRanges(undefined, matrix).ranges.forEach(range => next.addRange(new Range(range).model));
    return next;
  }

  // `sheets` are the sheets of the workbook in order: [{id}, ...]. A name of one sheet has the
  // place of it here, and is gone if the sheet is gone
  getModel(sheets) {
    const list = [];
    this._entries.forEach(({name, sheetId, matrix, formula, attributes}) => {
      const model = matrix ? this.getRanges(name, matrix) : {name, ranges: [], formula};
      if (!model.ranges.length && !formula) return;
      if (sheetId !== undefined) {
        model.localSheetId = sheets ? sheets.findIndex(sheet => sheet.id === sheetId) : -1;
        if (model.localSheetId < 0) return;
      }
      if (attributes) model.attributes = attributes;
      list.push(model);
    });
    return list;
  }

  setModel(value, sheets) {
    // value is [ { name, ranges, ... }, ... ]
    this._entries = new Map();
    let left = MAX_ALL_CELLS;
    (value || []).forEach(({name, ranges, formula, localSheetId, attributes}) => {
      const entry = {name, attributes};
      const sheet = localSheetId !== undefined && sheets && sheets[localSheetId];
      if (sheet) entry.sheetId = sheet.id;
      this._addEntry(entry);
      if (formula) {
        entry.formula = formula;
        return;
      }
      const matrix = (entry.matrix = new CellMatrix());
      ranges.forEach(rangeStr => {
        if (!isRange.test(rangeStr)) return;
        const location = colCache.decodeEx(rangeStr);
        const {count} = location.top ? new Range(location) : {count: 1};
        if (count > MAX_CELLS || count > left) {
          matrix.addRange(location.top ? location : new Range(rangeStr).model);
        } else {
          left -= count;
          matrix.addCellEx(location);
        }
      });
    });
  }

  get model() {
    return this.getModel();
  }

  set model(value) {
    this.setModel(value);
  }
}

module.exports = DefinedNames;
