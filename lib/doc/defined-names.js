'use strict';

const lazy = require('../utils/lazy')({
  colCache: () => require('../utils/col-cache'),
  CellMatrix: () => require('../utils/cell-matrix'),
  References: () => require('../utils/references'),
  SpliceReferences: () => require('../utils/splice-references'),
  Range: () => require('./range'),
});

const isRange = /^(?:.*!)?[$][A-Z]+[$]\d+(?::[$][A-Z]+[$]\d+)?$/;
const isPlace = /^(?:.*!)?[$][A-Z]+[$][1-9]\d*(?::[$][A-Z]+[$][1-9]\d*)?$/;
const keyOfEntry = (name, sheetId) => (sheetId === undefined ? name : `${sheetId}\n${name}`);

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
//    isLost      true if its cells went away with their rows or columns
//    place       the only range, in the entries that are only to write
class DefinedNames {
  // `workbook` knows the former names of the sheets. It is no function that asks for them: one for each
  // workbook made the export of many rows 7% slower in V8
  constructor(workbook) {
    this._workbook = workbook;
    this._all = new Map();
    // the names of a file, until somebody asks for them. Most programs never do
    this._ofFile = undefined;
  }

  get _entries() {
    if (this._ofFile) {
      const {value, ids} = this._ofFile;
      this._ofFile = undefined;
      this._all = this._entriesOf(value, ids);
    }
    return this._all;
  }

  // How the names can call a sheet: its name in small letters, or {has(name, names)}. See former-names.js
  keyOf(sheetName) {
    const {_workbook: workbook} = this;
    return workbook && workbook._keyOfName ? workbook._keyOfName(sheetName) : sheetName.toLowerCase();
  }

  // the SheetNames of the workbook, if a sheet had another name
  sheetNames() {
    return this._workbook && this._workbook._sheetNames;
  }

  _allNamesIn({sheets, ranges}) {
    return [...new Set(Object.keys(sheets).concat(ranges.map(range => range.sheetName)))];
  }

  // the names of a sheet that a matrix has
  _namesIn(matrix, sheetName, key) {
    if (typeof key === 'string') return [sheetName];
    const all = this._allNamesIn(matrix);
    const names = all.map(name => name.toLowerCase());
    return all.filter((name, i) => key.has(names[i], names));
  }

  _entry(name, sheetId) {
    return this._entries.get(keyOfEntry(name, sheetId));
  }

  _addEntry(entry) {
    this._entries.set(keyOfEntry(entry.name, entry.sheetId), entry);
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
      entry.matrix = new lazy.CellMatrix();
      entry.formula = undefined;
    }
    entry.isLost = false;
    return entry.matrix;
  }

  _eachMatrix(callback) {
    this._entries.forEach(({name, matrix}) => {
      if (matrix) callback(matrix, name);
    });
  }

  // add a name to a cell. locStr in the form SheetName!$col$row or SheetName!$c1$r1:$c2:$r2
  add(locStr, name) {
    const location = lazy.colCache.decodeEx(locStr);
    this.addEx(location, name);
  }

  // `sheetId` is the sheet of the cell
  addEx(location, name, sheetId) {
    const names = this.sheetNames();
    // or the old names in it would be as old as this one
    if (names) {
      const entry = this._entry(name, sheetId) || this._entry(name);
      if (entry) this._renameSheets(entry, names, names.isOnlyOf(location.sheetName));
    }
    const matrix = this.getMatrix(name, sheetId);
    if (location.top) {
      if (new lazy.Range(location).count > MAX_CELLS) {
        matrix.addRange(location);
        return;
      }
      for (let col = location.left; col <= location.right; col++) {
        for (let row = location.top; row <= location.bottom; row++) {
          const address = {
            sheetName: location.sheetName,
            address: lazy.colCache.n2l(col) + row,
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
    const location = lazy.colCache.decodeEx(locStr);
    this.removeEx(location, name);
  }

  removeEx(location, name) {
    this._removeFrom(location, other => other === name);
  }

  removeAllNames(location) {
    this._removeFrom(location, () => true);
  }

  _removeFrom(location, isWanted) {
    const key = this.keyOf(`${location.sheetName}`);
    this._eachMatrix((matrix, name) => {
      if (!isWanted(name)) return;
      // as in most workbooks
      if (typeof key === 'string') {
        matrix.removeCellEx(location);
        return;
      }
      this._namesIn(matrix, location.sheetName, key).forEach(sheetName =>
        matrix.removeCellEx({...location, sheetName})
      );
    });
  }

  forEach(callback) {
    this._eachMatrix((matrix, name) => {
      matrix.forEach(cell => {
        callback(name, cell);
      });
      matrix.ranges.forEach(range => {
        new lazy.Range(range).forEachAddress((address, row, col) => {
          callback(name, {sheetName: range.sheetName, address, row, col});
        });
      });
    });
  }

  // get all the names of a cell
  getNames(addressStr) {
    return this.getNamesEx(lazy.colCache.decodeEx(addressStr));
  }

  getNamesEx(address) {
    const names = new Set();
    const key = this.keyOf(`${address.sheetName}`);
    this._eachMatrix((matrix, name) => {
      if (typeof key === 'string') {
        if (matrix.findCellEx(address)) names.add(name);
        return;
      }
      const isThere = sheetName => matrix.findCellEx({...address, sheetName});
      if (this._namesIn(matrix, address.sheetName, key).some(isThere)) names.add(name);
    });
    return [...names];
  }

  _explore(matrix, cell) {
    cell.mark = false;
    const {sheetName} = cell;

    const range = new lazy.Range(cell.row, cell.col, cell.row, cell.col, sheetName);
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

    // mark and sweep! Almost all names have one cell, and there is nothing to look for around it
    const cells = [];
    matrix.forEach(cell => {
      cell.mark = true;
      cells.push(cell);
    });
    const [{sheetName, row, col} = {}] = cells;
    const found =
      cells.length === 1
        ? [new lazy.Range(row, col, row, col, sheetName)]
        : cells.map(cell => cell.mark && this._explore(matrix, cell)).filter(Boolean);
    const ranges = found
      .concat(matrix.ranges.map(range => new lazy.Range(range)))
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
          cell.address = lazy.colCache.n2l(col) + row;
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

  get isEmpty() {
    const {_ofFile: names} = this;
    return names ? !names.value.length : !this._all.size;
  }

  // Rows or columns came or went, see splice-references.js. The names of places always follow, and the
  // formulas that calculate something only with `withFormulas`
  splice(sheetName, change, withFormulas) {
    const {axis, start, removed, inserted} = change;
    const key = this.keyOf(sheetName);
    this._entries.forEach(entry => {
      const {matrix, formula} = entry;
      if (matrix) {
        let losesCells = false;
        this._namesIn(matrix, sheetName, key).forEach(name => {
          const isGone = axis === 'row' && inserted < 100 ? matrix.moveFewRows(name, change) : undefined;
          losesCells = losesCells || (isGone === undefined ? matrix.hasCellsIn(name, change) : isGone);
          if (isGone !== undefined) return;
          entry.matrix = this._withRoom(entry.matrix, name, inserted);
          entry.matrix[axis === 'row' ? 'spliceRows' : 'spliceColumns'](name, start, removed, inserted);
          this.normaliseMatrix(entry.matrix, name);
        });
        if (losesCells && entry.matrix.isEmpty) entry.isLost = true;
      } else if (typeof formula === 'string') {
        if (!entry.parsed || entry.parsed.formula !== formula) {
          const parsed = lazy.References.parse(formula);
          entry.parsed = {formula, parsed, isList: isListOfPlaces(parsed)};
        }
        const {parsed, isList} = entry.parsed;
        const next = isList || withFormulas ? lazy.SpliceReferences.spliceNameFormula(parsed, change, key) : parsed;
        if (next !== parsed) {
          entry.formula = next.text;
          entry.parsed = {formula: entry.formula, parsed: next, isList};
        }
      }
    });
  }

  // The names, in small letters, that have other cells after a change of a sheet
  namesOfCut(sheetName, change) {
    const key = this.keyOf(sheetName);
    const names = [];
    this._entries.forEach(({name, matrix, formula, parsed: known}) => {
      let isCut = false;
      if (matrix) {
        isCut = this._namesIn(matrix, sheetName, key).some(own => matrix.isCut(own, change));
      } else if (typeof formula === 'string') {
        const parsed = known && known.formula === formula ? known.parsed : lazy.References.parse(formula);
        const splicer = lazy.SpliceReferences.cellSplicer(change, key, false);
        splicer.splice(parsed);
        isCut = splicer.isOther;
      }
      if (isCut) names.push(name.toLowerCase());
    });
    return names;
  }

  changeFormulas(change) {
    this._entries.forEach(entry => {
      if (typeof entry.formula === 'string') entry.formula = change(entry.formula);
    });
  }

  // how many names have cells in a sheet. The name is in small letters
  countOf(sheetName) {
    let count = 0;
    this._eachMatrix(matrix => {
      if (!matrix.isEmpty && this._allNamesIn(matrix).some(name => name.toLowerCase() === sheetName)) count++;
    });
    return count;
  }

  // the names of now for the sheets of the cells, see SheetNames
  renameSheets(names) {
    this._entries.forEach(entry => {
      if (this._renameSheets(entry, names, true)) names.count.unsure++;
    });
  }

  // gives true if they can be other sheets
  _renameSheets(entry, names, keepsGone) {
    const {matrix} = entry;
    if (!matrix) return false;
    const all = this._allNamesIn(matrix).map(name => name.toLowerCase());
    const {owners, isUnsure} = names.resolve(all, keepsGone);
    if (!owners.size) return isUnsure;
    entry.matrix = new lazy.CellMatrix();
    // without the cells of a sheet that is gone, if another one has its name
    const rename = add => place => {
      const {now} = owners.get(place.sheetName.toLowerCase()) || {now: place.sheetName};
      if (now !== undefined) add({...place, sheetName: now});
    };
    matrix.forEach(rename(cell => entry.matrix.addCellEx(cell)));
    matrix.ranges.forEach(rename(range => entry.matrix.addRange(range)));
    return isUnsure;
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
    const next = new lazy.CellMatrix();
    this.getRanges(undefined, matrix).ranges.forEach(range => next.addRange(new lazy.Range(range).model));
    return next;
  }

  // `sheets` are the sheets of the workbook in order: [{id}, ...]. A name of one sheet has the
  // place of it here, and is gone if the sheet is gone. A name whose cells went away says so, as in Excel
  getModel(sheets) {
    const list = [];
    const lost = [];
    const {_ofFile: names} = this;
    const entries = names ? this._entriesOf(names.value, names.ids, true) : this._entries;
    entries.forEach(({name, sheetId, matrix, formula, attributes, place, isLost}) => {
      let model = place ? {name, ranges: [place]} : {name, ranges: [], formula};
      if (matrix) model = this.getRanges(name, matrix);
      const isGone = !!sheets && isLost && !name.startsWith('_xlnm.');
      if (isGone) model.formula = lazy.References.LOST;
      else if (!model.ranges.length && !formula) return;
      if (sheetId !== undefined) {
        model.localSheetId = sheets ? sheets.findIndex(sheet => sheet.id === sheetId) : -1;
        if (model.localSheetId < 0) return;
      }
      if (attributes) model.attributes = attributes;
      (isGone ? lost : list).push(model);
    });
    if (!lost.length) return list;
    // Excel repairs a file with a name twice. A table has one too
    const keyOf = ({name, localSheetId = ''}) => `${localSheetId} ${name.toLowerCase()}`;
    const tables = sheets.flatMap(sheet => (sheet && sheet.tables) || []);
    const others = tables.map(({displayName, name}) => ({name: `${displayName || name}`}));
    const taken = new Set([...list, ...others].map(keyOf));
    return list.concat(lost.filter(entry => !taken.has(keyOf(entry)) && taken.add(keyOf(entry))));
  }

  // `isFile` is for a model that nobody else has
  setModel(value, sheets, isFile) {
    // value is [ { name, ranges, ... }, ... ]
    const ids = sheets && sheets.map(sheet => sheet && sheet.id);
    const waits = isFile && value;
    this._ofFile = waits ? {value, ids} : undefined;
    this._all = waits ? undefined : this._entriesOf(value || [], ids);
  }

  // With `isToWrite`, a name of one range has no matrix
  _entriesOf(value, ids, isToWrite) {
    const entries = new Map();
    let left = MAX_ALL_CELLS;
    value.forEach(({name, ranges, formula, localSheetId, attributes}) => {
      const entry = {name, attributes};
      const id = localSheetId !== undefined && ids ? ids[localSheetId] : undefined;
      if (id !== undefined) entry.sheetId = id;
      entries.set(keyOfEntry(name, entry.sheetId), entry);
      if (formula) {
        entry.formula = formula;
        return;
      }
      if (isToWrite && ranges.length === 1 && isPlace.test(ranges[0])) {
        entry.place = new lazy.Range(ranges[0]).$shortRange;
        return;
      }
      const matrix = (entry.matrix = new lazy.CellMatrix());
      ranges.forEach(rangeStr => {
        if (!isRange.test(rangeStr)) return;
        const location = lazy.colCache.decodeEx(rangeStr);
        const {count} = location.top ? new lazy.Range(location) : {count: 1};
        if (count > MAX_CELLS || count > left) {
          matrix.addRange(location.top ? location : new lazy.Range(rangeStr).model);
        } else {
          left -= count;
          matrix.addCellEx(location);
        }
      });
    });
    return entries;
  }

  get model() {
    return this.getModel();
  }

  set model(value) {
    this.setModel(value);
  }
}

module.exports = DefinedNames;
