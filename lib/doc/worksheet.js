const _ = require('../utils/under-dash');

const colCache = require('../utils/col-cache');
const Range = require('./range');
const Row = require('./row');
const Column = require('./column');
const {checkName} = require('./sheet-name');
const headerFooterOf = require('./header-footer');
const DataValidations = require('./data-validations');
const Cell = require('./cell');
const PageSetupXform = require('../xlsx/xform/sheet/page-setup-xform');
const lazy = require('../utils/lazy')({
  Image: () => require('./image'),
  RangeIndex: () => require('../utils/range-index'),
  SheetSizes: () => require('../utils/sheet-sizes'),
  Chart: () => require('./chart'),
  FileChart: () => require('./file-chart'),
  Note: () => require('./note'),
  Table: () => require('./table'),
  LoadedTable: () => require('./loaded-table'),
  PivotTable: () => require('./pivot-table'),
  Encryptor: () => require('../utils/encryptor'),
  CopyStyle: () => require('../utils/copy-style'),
  Moves: () => require('../xlsx/keep/moves'),
  Places: () => require('../xlsx/keep/places'),
  FollowSplice: () => require('./follow-splice'),
  SpliceTables: () => require('./splice-tables'),
  TableNames: () => require('./table-names'),
  MoveFormulas: () => require('./move-formulas'),
  AllFormulas: () => require('./all-formulas'),
  Warnings: () => require('../xlsx/keep/warnings').Warnings,
  MoveImages: () => require('./move-images'),
  SpliceReferences: () => require('../utils/splice-references'),
  SharedFormula: () => require('../utils/shared-formula'),
  Splice: () => require('./splice'),
});

const MAX_ROW = 1048576;
const MAX_COLUMN = 16384;

// A merge makes all its cells, up to this many. A file of a few KB can merge the whole sheet, which
// is 17 billion cells. In a bigger merge only the cells that somebody asks for are made
const MAX_MERGE = 131072;
// and the same when all the merges of the files in a workbook together have more cells than this,
// plus two for each merge
const MAX_MERGED = 1e6;

const hasKeys = object => {
  // eslint-disable-next-line guard-for-in, no-restricted-syntax
  for (const _key in object) return true;
  return false;
};

const commitTables = worksheet => {
  if (hasKeys(worksheet.tables)) worksheet.getTables().forEach(table => table.table && table.commit());
};

// of a sheet without `columns`. A file may have many of them
const NO_KEYS = Object.freeze(Object.create(null));

// the charts of the API, if there are some
const settleCharts = workbook => {
  const sheets = workbook._chartsheets || [];
  const hasCharts = sheet => !!sheet && !!sheet._charts && sheet._charts.length > 0;
  if (sheets.length || workbook.worksheets.some(hasCharts)) lazy.Chart.settleAll(workbook);
};

// For those who write the model. It is not a part of the model. Not with a getter: V8 would keep each one with the
// shape of the model, and with it the whole sheet until the next full collection
const withSizes = (model, worksheet) =>
  Object.defineProperty(model, 'sizes', {value: new lazy.SheetSizes.SheetSizes(worksheet), configurable: true});

// Worksheet requirements
//  Operate as sheet inside workbook or standalone
//  Load and Save from file and stream
//  Access/Add/Delete individual cells
//  Manage column widths and row heights

class Worksheet {
  constructor(options) {
    options = options || {};
    this._workbook = options.workbook;

    // in a workbook, each sheet will have a number
    this.id = options.id;
    this.orderNo = options.orderNo;

    // and a name
    if (options.isFile && options.name) this._setName(options.name);
    else this.name = options.name;

    // add a state
    this.state = options.state || 'visible';

    // rows allows access organised by row. Sparse array of arrays indexed by row-1, col
    // Note: _rows is zero based. Must subtract 1 to go from cell.row to index
    this._rows = [];

    // column definitions
    this._columns = null;

    // column keys (addRow convenience): key ==> this._collumns index
    this._keys = NO_KEYS;

    // keep record of all merges
    this._merges = {};
    // a RangeIndex, with the first one
    this._mergeRanges = undefined;
    // the big ones, whose cells are not all there: Range => {master, ignoreStyle}
    this._wideMerges = null;

    // record of all row and column pageBreaks
    this.rowBreaks = [];

    // for tabColor, default row height, outline levels, etc
    this.properties = Object.assign(
      {},
      {
        defaultRowHeight: 15,
        dyDescent: 55,
        outlineLevelCol: 0,
        outlineLevelRow: 0,
      },
      options.properties
    );

    // for all things printing. A sheet of a file gets those of its model
    this.pageSetup = options.isFile ? undefined : Object.assign(
      {},
      {
        margins: {left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3},
        orientation: 'portrait',
        horizontalDpi: 4294967295,
        verticalDpi: 4294967295,
        fitToPage: !!(
          options.pageSetup &&
          (options.pageSetup.fitToWidth || options.pageSetup.fitToHeight) &&
          !options.pageSetup.scale
        ),
        pageOrder: 'downThenOver',
        blackAndWhite: false,
        draft: false,
        cellComments: 'None',
        errors: 'displayed',
        scale: 100,
        fitToWidth: 1,
        fitToHeight: 1,
        paperSize: undefined,
        showRowColHeaders: false,
        showGridLines: false,
        firstPageNumber: undefined,
        horizontalCentered: false,
        verticalCentered: false,
        rowBreaks: null,
        colBreaks: null,
      },
      options.pageSetup
    );

    this.headerFooter = headerFooterOf(options.headerFooter);

    this.dataValidations = new DataValidations();

    // for freezepanes, split, zoom, gridlines, etc
    this.views = options.views || [];

    this.autoFilter = options.autoFilter || null;

    // for images, etc
    this._media = [];

    // the ones of addChart
    this._charts = [];

    // worksheet protection
    this.sheetProtection = null;

    // for tables
    this.tables = {};

    this.pivotTables = [];

    this.conditionalFormattings = [];
  }

  get name() {
    return this._name;
  }

  set name(name) {
    if (name === undefined) {
      name = `sheet${this.id}`;
    }

    if (this._name === name) return;

    this._setName(checkName(name));
  }

  // also for the names in a file. Other programs give names that Excel does not
  _setName(name) {
    this._workbook._checkFreeName(name, this);

    // the charts know the sheet by its old name still
    if (this._name !== undefined) settleCharts(this._workbook);
    const before = this._name;
    this._name = name;
    // for `_checkFreeName`: a workbook may have many sheets
    this._lowerName = name.toLowerCase();
    if (before === undefined || before.toLowerCase() === name.toLowerCase()) return;
    // the formulas know it by its old name too. See former-names.js
    this._workbook._rememberName(before, this);
    if (this._workbook.moveFormulas) this._renameInFormulas();
  }

  _renameInFormulas() {
    const {workbook} = this;
    const {_sheetNames: names} = workbook;
    names.keepsGone = true;
    const {unsure} = names.count;
    lazy.AllFormulas.changeAllFormulas(workbook, names);
    workbook.definedNames.renameSheets(names);
    // nobody can know it after this
    const count = names.count.unsure - unsure;
    if (count) new lazy.Warnings(workbook.warnings).add('formulas.late', undefined, count);
    workbook._formerNames.settle();
  }

  get workbook() {
    return this._workbook;
  }

  // when you're done with this worksheet, call this to remove from workbook
  destroy() {
    settleCharts(this._workbook);
    this._workbook.removeWorksheetEx(this);
  }

  // Get the bounding range of the cells in this worksheet
  get dimensions() {
    const dimensions = new Range();
    this._rows.forEach(row => {
      if (row) {
        const rowDims = row.dimensions;
        if (rowDims) {
          dimensions.expand(row.number, rowDims.min, row.number, rowDims.max);
        }
      }
    });
    return dimensions;
  }

  // =========================================================================
  // Columns

  // get the current columns array.
  get columns() {
    return this._columns;
  }

  // set the columns from an array of column definitions.
  // Note: any headers defined will overwrite existing values.
  set columns(value) {
    // calculate max header row count
    this._headerRowCount = value.reduce((pv, cv) => {
      const headerCount = (cv.header && 1) || (cv.headers && cv.headers.length) || 0;
      return Math.max(pv, headerCount);
    }, 0);

    // construct Column objects
    const columns = (this._columns = Column.createList(this));
    value.forEach(defn => {
      const column = new Column(this, columns.length + 1, false);
      columns.push(column);
      column.defn = defn;
    });
  }

  getColumnKey(key) {
    return this._keys[key];
  }

  setColumnKey(key, value) {
    if (this._keys === NO_KEYS) this._keys = Object.create(null);
    this._keys[key] = value;
  }

  deleteColumnKey(key) {
    delete this._keys[key];
  }

  eachColumnKey(f) {
    _.each(this._keys, f);
  }

  // get a single column by col number. If it doesn't exist, create it and any gaps before it
  getColumn(c) {
    if (typeof c === 'string') {
      // if it matches a key'd column, return that
      const col = this._keys[c];
      if (col) return col;

      // otherwise, assume letter
      c = colCache.l2n(c);
    }
    if (!this._columns) {
      this._columns = Column.createList(this);
    }
    if (c > this._columns.length) {
      let n = this._columns.length + 1;
      while (n <= c) {
        this._columns.push(new Column(this, n++));
      }
    }
    return this._columns[c - 1];
  }

  spliceColumns(start, count, ...inserts) {
    const change = this._changeOf('column', start, count, inserts.length);
    const {removed, inserted} = change;
    const rows = this._rows;
    // a new column can have more values than there are rows
    const nRows = inserts.reduce((n, insert) => Math.max(n, (insert && insert.length) || 0), rows.length);
    if (inserted > removed) {
      const isTooWide = row =>
        row && row.dimensions && row.dimensions.max + inserted - removed > MAX_COLUMN;
      if (rows.some(isTooWide)) {
        throw new Error('Cannot insert columns: the last columns of the sheet have values');
      }
    }

    const finish = this._beforeSplice(change);
    this._spliceDefinitions(change);
    for (let i = 0; i < nRows; i++) {
      // must iterate over all rows whether they exist yet or not
      const row = inserted ? this.getRow(i + 1) : rows[i];
      if (row) row._spliceSlots(start, removed, inserts.map(insert => insert && insert[i]));
    }
    if (finish) finish();
  }

  // splice column definitions. Each Column stays where it is, and gets what another one had
  _spliceDefinitions({start, removed, inserted}) {
    if (!this._columns) this._columns = Column.createList(this);
    const columns = this._columns;
    const nEnd = columns.length;
    const move = inserted - removed;
    for (let i = start; i < start + removed && i <= nEnd; i++) columns[i - 1]._clear();
    if (move < 0) {
      for (let i = start + removed; i <= nEnd; i++) columns[i + move - 1]._takeFrom(columns[i - 1]);
      columns.length = Math.max(Math.min(nEnd, start + inserted - 1), nEnd + move);
    } else if (move > 0) {
      for (let i = nEnd; i >= start + removed; i--) {
        if (i + move <= MAX_COLUMN) this.getColumn(i + move)._takeFrom(columns[i - 1]);
        else columns[i - 1]._clear();
      }
    }
    if (inserted) this.getColumn(start + inserted - 1);
  }

  _changeOf(axis, start, count, inserted) {
    // splice.js knows it too, but a sheet with only cells does not need to load that
    const max = axis === 'row' ? MAX_ROW : MAX_COLUMN;
    if (!(start >= 1 && start <= max)) {
      throw new Error(`Cannot splice at ${axis} ${start}. Excel supports ${axis}s from 1 to ${max}`);
    }
    // what the user has changed in the tables and is not in the cells yet
    if (this.workbook.moveFormulas) this.workbook.worksheets.forEach(commitTables);
    else commitTables(this);
    return {axis, start, removed: Math.min(Math.max(count, 0) || 0, max - start + 1), inserted};
  }

  // All that knows the addresses of the cells. `change` is {axis, start, removed, inserted}, see
  // splice.js. It gives what to do when the cells are in their new places, or undefined if there is nothing
  _beforeSplice(change) {
    // the merges are often all that there is
    if (this._hasOnlyCells()) return hasKeys(this._merges) ? lazy.Splice.moveWithCells(this, change) : undefined;
    const net = lazy.SpliceReferences.netChange(change);
    // only empty cells move, or none: the names and the formulas follow then, and the rest stays, as in ExcelJS
    const isTail = !!net && lazy.Splice.isAtEnd(this, net);
    const after = [];
    // this one throws if a table cannot follow
    const finishTables = lazy.SpliceTables.spliceTables(this, change, net, isTail, Cell);
    // this one makes other shared formulas, so it is the first
    if (net && this.workbook.moveFormulas) {
      const tables = lazy.SpliceTables.tablesOfCut(this, net);
      after.push(lazy.MoveFormulas.moveFormulas(this, net, change, Cell, tables));
    }
    after.unshift(lazy.Splice.moveWithCells(this, change));
    if (net && !isTail) after.push(lazy.MoveImages.moveImages(this, this._placesOfShapes(), net));
    return () => {
      after.forEach(finish => finish());
      this._moveKept(change, isTail ? undefined : net);
      if (isTail) {
        lazy.FollowSplice.followTail(this, net);
      } else {
        if (change.axis === 'row') lazy.Splice.movePageBreaks(this, change);
        if (net) lazy.FollowSplice.followSplice(this, net);
      }
      if (net && this.workbook.moveFormulas) lazy.SpliceTables.moveTableFormulas(this, net, isTail);
      if (finishTables) finishTables();
    };
  }

  // True if there is nothing but merges to take along with the cells, here or in the other sheets, that can look at
  // this one. Many scripts insert the rows one by one
  _hasOnlyCells() {
    const {workbook} = this;
    if (this._preserved || this._hasSharedFormulas || workbook.moveFormulas) return false;
    if (hasKeys(this.tables) || this._media.length || this.autoFilter) return false;
    if (this.rowBreaks && this.rowBreaks.length) return false;
    const {printArea, printTitlesRow, printTitlesColumn} = this.pageSetup || {};
    if (printArea || printTitlesRow || printTitlesColumn) return false;
    if (workbook._chartsheets.length || (workbook._names && !workbook._names.isEmpty)) return false;
    for (const sheet of workbook._worksheets) {
      if (!sheet) continue;
      const {_charts: charts, _conditionalFormattings: formattings, dataValidations: rules} = sheet;
      if (charts.length || (formattings && formattings.length) || (rules && hasKeys(rules._model))) return false;
    }
    return true;
  }

  // The same for `row.splice`: only what belongs to the cells of that row moves. A validation is often one for a column,
  // so it takes the option to split it
  _beforeRowSplice(row, start, count, inserted) {
    const {moveFormulas: isMoving} = this.workbook;
    if (!isMoving && !this._preserved && !this._hasSharedFormulas && !hasKeys(this._merges)) return undefined;
    const change = {axis: 'column', start, removed: Math.max(count, 0) || 0, inserted, row};
    const net = isMoving ? lazy.SpliceReferences.netChange(change) : undefined;
    const isTail = !!net && lazy.Splice.isAtEnd(this, net);
    const finish = lazy.Splice.moveWithCells(this, change);
    return () => {
      finish();
      this._moveKept(change);
      if (net && !isTail) this.dataValidations.splice(net, this.workbook._keyOfSheet(this), true);
    };
  }

  get lastColumn() {
    return this.getColumn(this.columnCount);
  }

  get columnCount() {
    let maxCount = 0;
    this.eachRow(row => {
      maxCount = Math.max(maxCount, row.cellCount);
    });
    return maxCount;
  }

  get actualColumnCount() {
    // performance nightmare - for each row, counts all the columns used
    const counts = [];
    let count = 0;
    this.eachRow(row => {
      row.eachCell(({col}) => {
        if (!counts[col]) {
          counts[col] = true;
          count++;
        }
      });
    });
    return count;
  }

  // =========================================================================
  // Rows

  _commitRow() {
    // nop - allows streaming reader to fill a document
  }

  get _lastRowNumber() {
    if (this._lazy) return this._madeRows.length;
    // need to cope with results of splice
    const rows = this._rows;
    let n = rows.length;
    while (n > 0 && rows[n - 1] === undefined) {
      n--;
    }
    return n;
  }

  get _nextRow() {
    return this._lastRowNumber + 1;
  }

  get lastRow() {
    return this._rows[this._lastRowNumber - 1];
  }

  // find a row (if exists) by row number
  findRow(r) {
    return this._rowAt(r);
  }

  // find multiple rows (if exists) by row number
  findRows(start, length) {
    return this._rows.slice(start - 1, start - 1 + length);
  }

  get rowCount() {
    return this._lastRowNumber;
  }

  get actualRowCount() {
    // counts actual rows that have actual data
    let count = 0;
    this.eachRow(() => {
      count++;
    });
    return count;
  }

  // get a row by row number.
  getRow(r) {
    let row = this._rowAt(r);
    if (!row) {
      row = this._madeRows[r - 1] = new Row(this, r);
    }
    return row;
  }

  // get multiple rows by row number.
  getRows(start, length) {
    if (length < 1) return undefined;
    const rows = [];
    for (let i = start; i < start + length; i++) {
      rows.push(this.getRow(i));
    }
    return rows;
  }

  addRow(value, style = 'n') {
    const rowNo = this._nextRow;
    const row = this.getRow(rowNo);
    row.values = value;
    this._setStyleOption(rowNo, style[0] === 'i' ? style : 'n');
    return row;
  }

  addRows(value, style = 'n') {
    const rows = [];
    value.forEach(row => {
      rows.push(this.addRow(row, style));
    });
    return rows;
  }

  insertRow(pos, value, style = 'n') {
    this.spliceRows(pos, 0, value);
    this._setStyleOption(pos, style);
    return this.getRow(pos);
  }

  insertRows(pos, values, style = 'n') {
    this.spliceRows(pos, 0, ...values);
    if (style !== 'n') {
      // copy over the styles
      for (let i = 0; i < values.length; i++) {
        if (style[0] === 'o' && this.findRow(values.length + pos + i) !== undefined) {
          this._copyStyle(values.length + pos + i, pos + i, style[1] === '+');
        } else if (style[0] === 'i' && this.findRow(pos - 1) !== undefined) {
          this._copyStyle(pos - 1, pos + i, style[1] === '+');
        }
      }
    }
    return this.getRows(pos, values.length);
  }

  // set row at position to same style as of either pervious row (option 'i') or next row (option 'o')
  _setStyleOption(pos, style = 'n') {
    if (style[0] === 'o' && this.findRow(pos + 1) !== undefined) {
      this._copyStyle(pos + 1, pos, style[1] === '+');
    } else if (style[0] === 'i' && this.findRow(pos - 1) !== undefined) {
      this._copyStyle(pos - 1, pos, style[1] === '+');
    }
  }

  _copyStyle(src, dest, styleEmpty = false) {
    const rSrc = this.getRow(src);
    const rDst = this.getRow(dest);
    rDst.style = lazy.CopyStyle.copyStyle(rSrc.style);
    // eslint-disable-next-line no-loop-func
    rSrc.eachCell({includeEmpty: styleEmpty}, (cell, colNumber) => {
      rDst.getCell(colNumber).style = lazy.CopyStyle.copyStyle(cell.style);
    });
    rDst._copyHeight(rSrc);
  }

  duplicateRow(rowNum, count, insert = false) {
    // create count duplicates of rowNum
    // either inserting new or overwriting existing rows

    const change = this._changeOf('row', rowNum + 1, insert ? 0 : count, Math.max(count, 0) || 0);
    // one without cells is a row too
    const rSrc = this.getRow(rowNum);
    const inserts = new Array(count).fill(rSrc.values).map((values, i) => {
      const copy = values.slice();
      rSrc._eachFormula(cell => {
        copy[cell.col] = lazy.Splice.valueForCopy(cell, i + 1);
      });
      return copy;
    });
    this._spliceRows({...change, isCopy: true, height: rSrc.height}, inserts);
    if (this.workbook.moveFormulas) this._slideCopies(rSrc, count);

    // now copy styles...
    for (let i = 0; i < count; i++) {
      const rDst = this.getRow(rowNum + 1 + i);
      rDst.style = rSrc.style;
      rDst._copyHeight(rSrc);
      // eslint-disable-next-line no-loop-func
      rSrc.eachCell({includeEmpty: true}, (cell, colNumber) => {
        rDst.getCell(colNumber).style = cell.style;
      });
    }
  }

  // the formulas in the copies of a row look at other cells, as when one copies it in Excel
  _slideCopies(row, count) {
    row.values.forEach((value, col) => {
      if (!value || !(value.formula || value.sharedFormula) || value.shareType === 'dataTable') return;
      const {formula} = row.getCell(col);
      for (let i = 1; formula && i <= count; i++) {
        const cell = this.getCell(row.number + i, col);
        cell.value = {...cell.value, sharedFormula: undefined, formula: lazy.SharedFormula.moveFormula(formula, i, 0)};
      }
    });
  }

  spliceRows(start, count, ...inserts) {
    this._spliceRows(this._changeOf('row', start, count, inserts.length), inserts);
  }

  _spliceRows(change, inserts) {
    const {start} = change;
    const {removed, inserted} = change;
    const rows = this._rows;
    const nEnd = rows.length;
    const move = inserted - removed;
    const finish = this._beforeSplice(change);

    // Each Row stays where it is, and gets what another one had. Two of them have the same cells until the other one
    // gets something else: to make it empty before that takes time
    const moveRow = i => {
      const source = rows[i - 1];
      if (source) {
        this.getRow(i + move)._takeFrom(source);
        return;
      }
      const other = rows[i + move - 1];
      if (other && i + move >= start + removed) other._clear();
      rows[i + move - 1] = undefined;
    };
    if (move < 0) {
      for (let i = start + removed; i <= nEnd; i++) moveRow(i);
      // somebody may still have these
      for (let i = Math.max(start + removed, nEnd + move + 1); i <= nEnd; i++) if (rows[i - 1]) rows[i - 1]._clear();
      rows.length = Math.max(Math.min(nEnd, start + inserted - 1), nEnd + move);
    } else if (move > 0) {
      for (let i = nEnd; i >= start + removed; i--) moveRow(i);
    }

    // now copy over the new values
    for (let i = 0; i < inserted; i++) {
      const isThere = rows[start + i - 1] !== undefined;
      const row = this.getRow(start + i);
      if (isThere) row._clear();
      row.values = inserts[i];
      // the pictures that move need it
      if (change.height) row.height = change.height;
    }

    while (rows.length && rows[rows.length - 1] === undefined) rows.length--;
    if (finish) finish();
  }

  // What came with a file, as charts and pivot tables, moves when the file is written: here are only the
  // lists of what happened. See ../xlsx/keep/moves.js. `change` is for what belongs to a cell, as its link,
  // and `net` for what is around the cells. That one is undefined if nothing moves there
  _moveKept(change, net) {
    if (!this._preserved) return;
    this._cellMoves = lazy.Moves.addMove(this._cellMoves, change);
    if (net) this._moves = lazy.Moves.addMove(this._moves, net);
  }

  // Where the charts and shapes of a file are, one for each anchor. See ../xlsx/keep/places.js
  _placesOfShapes() {
    const {drawing} = this._preserved || {};
    if (!drawing) return [];
    if (!this._places) this._places = drawing.anchors.map(({xml}) => lazy.Places.readPlace(xml));
    return this._places;
  }

  // iterate over every row in the worksheet, including maybe empty rows
  eachRow(options, iteratee) {
    if (!iteratee) {
      iteratee = options;
      options = undefined;
    }
    if (options && options.includeEmpty) {
      const n = this._rows.length;
      for (let i = 1; i <= n; i++) {
        iteratee(this.getRow(i), i);
      }
    } else {
      this._rows.forEach(row => {
        if (row && row.hasValues) {
          iteratee(row, row.number);
        }
      });
    }
  }

  // `eachRow` for one time only: the rows that are made for it do not stay in memory
  _passRows(iteratee) {
    const rows = this._madeRows;
    const source = this._lazy;
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i] || (source && source.has(i + 1) ? source.makeRow(this, i + 1) : undefined);
      if (row && row.hasValues) iteratee(row);
    }
  }

  // return all rows as sparse array
  getSheetValues() {
    const rows = [];
    this._rows.forEach(row => {
      if (row) {
        rows[row.number] = row.values;
      }
    });
    return rows;
  }

  // =========================================================================
  // Cells

  // returns the cell at [r,c] or address given by r. If not found, return undefined
  findCell(r, c) {
    const address = colCache.getAddress(r, c);
    const row = this._rowAt(address.row);
    return row ? row.findCell(address.col) : undefined;
  }

  // return the cell at [r,c] or address given by r. If not found, create a new one.
  getCell(r, c) {
    if (typeof r === 'number' && r > 0 && r % 1 === 0 && typeof c === 'number' && c > 0 && c <= 16384) {
      return this.getRow(r).getCell(c);
    }
    if (c === undefined && typeof r === 'string') {
      const place = colCache.placeOf(r);
      if (place) {
        const number = place % 2097152;
        const col = Math.floor(place / 2097152);
        const row = this._madeRows[number - 1] || this.getRow(number);
        // almost always, if a program comes back to the same cells
        const slot = row._slots[col - 1];
        return slot instanceof Cell ? slot : row.getCell(col);
      }
    }
    const address = colCache.getAddress(r, c);
    const row = this.getRow(address.row);
    return row.getCellEx(address);
  }

  // =========================================================================
  // Merge

  // convert the range defined by ['tl:br'], [tl,br] or [t,l,b,r] into a single 'merged' cell
  mergeCells(...cells) {
    const dimensions = new Range(cells);
    this._mergeCellsInternal(dimensions);
  }

  mergeCellsWithoutStyle(...cells) {
    const dimensions = new Range(cells);
    this._mergeCellsInternal(dimensions, true);
  }

  _mergeCellsInternal(dimensions, ignoreStyle, maxCells = MAX_MERGE) {
    if (dimensions.bottom > MAX_ROW) {
      throw new Error(`Cannot merge ${dimensions.range}. Excel supports rows from 1 to ${MAX_ROW}`);
    }

    // check cells aren't already merged
    if (this._mergeIndex.find(dimensions)) {
      throw new Error('Cannot merge already merged cells');
    }

    // apply merge
    const master = this.getCell(dimensions.top, dimensions.left);
    this._merges[master.address] = dimensions;
    this._mergeIndex.add(dimensions);
    if (dimensions.count > maxCells) {
      this._addWideMerge(dimensions, master, ignoreStyle);
      return;
    }
    for (let i = dimensions.top; i <= dimensions.bottom; i++) {
      for (let j = dimensions.left; j <= dimensions.right; j++) {
        // merge all but the master cell
        if (i > dimensions.top || j > dimensions.left) {
          const cell = this.getCell(i, j);
          cell.merge(master, ignoreStyle, this._isParsing ? cell._covered() : undefined);
        }
      }
    }
  }

  _addWideMerge(range, master, ignoreStyle) {
    if (!this._wideMerges) this._wideMerges = new Map();
    this._wideMerges.set(range, {master, ignoreStyle});
    // there may be no other cell yet
    master.addMergeRef();
    if (!this._isParsing) this._eachCellIn(range, cell => this._joinWideMerge(cell));
  }

  // a cell that is new, or was there before the merge
  _joinWideMerge(cell) {
    const wide = this._wideMerges.get(this._mergeIndex.findAt(cell.row, cell.col));
    if (wide && wide.master !== cell) {
      cell.merge(wide.master, wide.ignoreStyle, this._isParsing ? cell._covered() : undefined);
    }
  }

  // all the cells of a range that exist
  _eachCellIn({top, left, bottom, right}, callback) {
    const rows = this._rows;
    for (let i = top; i <= bottom && i <= rows.length; i++) {
      const row = rows[i - 1];
      for (let j = left; row && j <= right && j <= row.cellCount; j++) {
        const cell = row.findCell(j);
        if (cell) callback(cell);
      }
    }
  }

  _unMergeMaster(master) {
    // master is always top left of a rectangle
    const merge = this._merges[master.address];
    if (merge) {
      this._mergeIndex.remove(merge);
      if (this._wideMerges && this._wideMerges.delete(merge)) {
        master.releaseMergeRef();
        this._eachCellIn(merge, cell => cell.unmerge());
      } else {
        for (let i = merge.top; i <= merge.bottom; i++) {
          for (let j = merge.left; j <= merge.right; j++) {
            this.getCell(i, j).unmerge();
          }
        }
      }
      delete this._merges[master.address];
    }
  }

  // Before the cells of a merge move. If it will not be the same after that, its cells are free, but
  // they keep their styles. Gives what `_wideMerges` had for it
  _releaseMerge(range, master, isWhole) {
    this._mergeIndex.remove(range);
    const wide = this._wideMerges && this._wideMerges.get(range);
    if (wide) this._wideMerges.delete(range);
    if (!isWhole) {
      if (wide) master.releaseMergeRef();
      this._eachCellIn(range, cell => {
        if (lazy.Splice.isMergeCell(cell)) {
          const {covered} = cell._val.model;
          if (covered || this._coveredValues) {
            if (!this._coveredValues) this._coveredValues = new WeakMap();
            this._coveredValues.set(cell, covered);
          }
          cell._val.release();
          cell._setNull();
        }
      });
    }
    return wide;
  }

  // The same for one whose rows all move, with what is in them. False if it is not a usual one
  _liftMerge(range) {
    const {count} = range;
    // one of a single cell goes away
    if (count === 1 || count > MAX_MERGE || (this._wideMerges && this._wideMerges.has(range))) return false;
    this._mergeIndex.lift(range);
    return true;
  }

  // `_liftMerge` was true, and its rows are `move` rows below now. Only the address of its first cell is new
  _putMerge(range, move) {
    range.top += move;
    range.bottom += move;
    const {tl, top, left, bottom, right} = range;
    this._merges[tl] = range;
    this._mergeIndex.put(range);
    const rows = this._rows;
    const last = Math.min(bottom, rows.length);
    for (let i = top - 1; i < last; i++) {
      const row = rows[i];
      if (row) row._setMaster(left, right, tl);
    }
  }

  // the opposite of `_releaseMerge`, for the new place
  _restoreMerge(range, master, {isWhole, wide, change}) {
    const coveredOf = cell => this._coveredValues && this._coveredValues.get(cell);
    this._merges[range.tl] = range;
    this._mergeIndex.add(range);
    if (wide || range.count > MAX_MERGE) {
      if (!this._wideMerges) this._wideMerges = new Map();
      this._wideMerges.set(range, wide || {master});
      if (!isWhole) master.addMergeRef();
    }
    if (isWhole) {
      this._eachCellIn(range, cell => {
        if (lazy.Splice.isMergeCell(cell)) cell._val.model.master = master.address;
      });
    } else if (wide || range.count > MAX_MERGE) {
      this._eachCellIn(range, cell => {
        if (cell !== master && !lazy.Splice.isMergeCell(cell)) cell.merge(master, true, coveredOf(cell));
      });
    } else {
      const isNew = cell => lazy.Splice.isGone(cell, {...change, removed: change.inserted});
      for (let i = range.top; i <= range.bottom; i++) {
        for (let j = range.left; j <= range.right; j++) {
          const isThere = !!this.findCell(i, j);
          const cell = this.getCell(i, j);
          if (cell !== master) cell.merge(master, isThere && !isNew(cell), coveredOf(cell));
        }
      }
    }
  }

  get hasMerges() {
    // return true if this._merges has a merge object
    return _.some(this._merges, Boolean);
  }

  // scan the range defined by ['tl:br'], [tl,br] or [t,l,b,r] and if any cell is part of a merge,
  // un-merge the group. Note this function can affect multiple merges and merge-blocks are
  // atomic - either they're all merged or all un-merged.
  unMergeCells(...cells) {
    const dimensions = new Range(cells);

    // find any merges in that range and unmerge them
    let merge = this._mergeIndex.find(dimensions);
    while (merge) {
      this._unMergeMaster(this.getCell(merge.top, merge.left));
      merge = this._mergeIndex.find(dimensions);
    }
  }

  // ===========================================================================
  // Shared/Array Formula
  fillFormula(range, formula, results, shareType = 'shared') {
    // Define formula for top-left cell and share to rest
    const decoded = colCache.decode(range);
    const {top, left, bottom, right} = decoded;
    const width = right - left + 1;
    const masterAddress = colCache.encodeAddress(top, left);
    const isShared = shareType === 'shared';

    // work out result accessor
    let getResult;
    if (typeof results === 'function') {
      getResult = results;
    } else if (Array.isArray(results)) {
      if (Array.isArray(results[0])) {
        getResult = (row, col) => results[row - top][col - left];
      } else {
        // eslint-disable-next-line no-mixed-operators
        getResult = (row, col) => results[(row - top) * width + (col - left)];
      }
    } else {
      getResult = () => undefined;
    }
    let first = true;
    for (let r = top; r <= bottom; r++) {
      for (let c = left; c <= right; c++) {
        if (first) {
          this.getCell(r, c).value = {
            shareType,
            formula,
            ref: range,
            result: getResult(r, c),
          };
          first = false;
        } else {
          this.getCell(r, c).value = isShared
            ? {
                sharedFormula: masterAddress,
                result: getResult(r, c),
              }
            : getResult(r, c);
        }
      }
    }
  }

  // =========================================================================
  // Images
  addImage(imageId, range) {
    const model = {
      type: 'image',
      imageId,
      range,
    };
    this._media.push(new lazy.Image(this, model));
  }

  getImages() {
    return this._media.filter(m => m.type === 'image');
  }

  addBackgroundImage(imageId) {
    const model = {
      type: 'background',
      imageId,
    };
    this._media.push(new lazy.Image(this, model));
  }

  getBackgroundImageId() {
    const image = this._media.find(m => m.type === 'background');
    return image && image.imageId;
  }

  // =========================================================================
  // Charts

  // `range` is as in addImage. See ./chart-options.js for all that `options` can have
  addChart(options, range) {
    const chart = new lazy.Chart(this, options, range);
    this._charts.push(chart);
    return chart;
  }

  // those of the file, and then those of addChart
  getCharts() {
    const {drawing} = this._preserved || {};
    if (drawing && !this._fileCharts) this._fileCharts = lazy.FileChart.allOf(this, drawing);
    return [...(this._fileCharts || []), ...this._charts];
  }

  removeChart(chart) {
    if (chart && chart.isFromFile) lazy.FileChart.refuse();
    this._charts = this._charts.filter(own => own !== chart);
  }

  // =========================================================================
  // Worksheet Protection
  protect(password, options) {
    // TODO: make this function truly async
    // perhaps marshal to worker thread or something
    return new Promise(resolve => {
      this.sheetProtection = {
        sheet: true,
      };
      if (options && 'spinCount' in options) {
        // force spinCount to be integer >= 0
        options.spinCount = Number.isFinite(options.spinCount) ? Math.round(Math.max(0, options.spinCount)) : 100000;
      }
      if (password) {
        this.sheetProtection.algorithmName = 'SHA-512';
        this.sheetProtection.saltValue = lazy.Encryptor.randomBytes(16).toString('base64');
        this.sheetProtection.spinCount = options && 'spinCount' in options ? options.spinCount : 100000; // allow user specified spinCount
        this.sheetProtection.hashValue = lazy.Encryptor.convertPasswordToHash(
          password,
          'SHA512',
          this.sheetProtection.saltValue,
          this.sheetProtection.spinCount
        );
      }
      if (options) {
        this.sheetProtection = Object.assign(this.sheetProtection, options);
        if (!password && 'spinCount' in options) {
          delete this.sheetProtection.spinCount;
        }
      }
      resolve();
    });
  }

  unprotect() {
    this.sheetProtection = null;
  }

  // =========================================================================
  // Tables
  addTable(model) {
    const table = new lazy.Table(this, model);
    this._forgetTable(model.name);
    this.tables[model.name] = table;
    return table;
  }

  getTable(name) {
    return this.tables[name];
  }

  // the formulas can say the table. See lost-tables.js
  _forgetTable(name) {
    const table = this.tables[name];
    if (table) this.workbook._rememberLoss(table);
  }

  removeTable(name) {
    this._forgetTable(name);
    delete this.tables[name];
  }

  getTables() {
    return Object.values(this.tables);
  }

  // =========================================================================
  // Pivot Tables
  addPivotTable(model) {
    // eslint-disable-next-line no-console
    console.warn(
      `Warning: Pivot Table support is experimental. 
Please leave feedback at https://github.com/exceljs/exceljs/discussions/2575`
    );

    const pivotTable = lazy.PivotTable.makePivotTable(this, model);
    // a sheet of a file has no list
    if (!this.pivotTables) this.pivotTables = [];

    this.pivotTables.push(pivotTable);
    this.workbook.pivotTables.push(pivotTable);

    return pivotTable;
  }

  // ===========================================================================
  // Conditional Formatting
  // They follow the rows and columns when somebody asks for them: many scripts insert rows one by one
  get conditionalFormattings() {
    const changes = this._formattingChanges;
    if (changes) {
      this._formattingChanges = undefined;
      lazy.FollowSplice.spliceFormattings(this._conditionalFormattings, changes, () => this._warnOfRules());
    }
    return this._conditionalFormattings;
  }

  set conditionalFormattings(value) {
    this._formattingChanges = undefined;
    this._conditionalFormattings = value;
  }

  // `change` is {change, sheet, isOwn}, see splice-references.js
  _spliceFormattings(change) {
    if (!this._conditionalFormattings || !this._conditionalFormattings.length) return;
    if (!this._formattingChanges) this._formattingChanges = [];
    lazy.SpliceReferences.addChange(this._formattingChanges, change);
  }

  // see MAX_PARTS in splice-references.js
  _warnOfRules() {
    const warnings = new lazy.Warnings(this.workbook.warnings);
    warnings.isAgain = true;
    warnings.add('formulas.rules', this.name);
  }

  addConditionalFormatting(cf) {
    this.conditionalFormattings.push(cf);
  }

  removeConditionalFormatting(filter) {
    if (typeof filter === 'number') {
      this.conditionalFormattings.splice(filter, 1);
    } else if (filter instanceof Function) {
      this.conditionalFormattings = this.conditionalFormattings.filter(filter);
    } else {
      this.conditionalFormattings = [];
    }
  }

  // ===========================================================================
  // Deprecated
  get tabColor() {
    // eslint-disable-next-line no-console
    console.trace('worksheet.tabColor property is now deprecated. Please use worksheet.properties.tabColor');
    return this.properties.tabColor;
  }

  set tabColor(value) {
    // eslint-disable-next-line no-console
    console.trace('worksheet.tabColor property is now deprecated. Please use worksheet.properties.tabColor');
    this.properties.tabColor = value;
  }

  // ===========================================================================
  // Model

  get model() {
    const {merges, ...model} = this._modelWithoutRows();
    // with the pictures themselves, for a sheet of another workbook
    model.media = this._media.map(medium => medium.model);
    model.tables = Object.values(this.tables).map(table => table.model);

    // ==========================================================
    // Rows
    const rows = (model.rows = []);
    const dimensions = (model.dimensions = new Range());
    this._rows.forEach(row => {
      const rowModel = row && row.model;
      if (rowModel) {
        if (rowModel.max || rowModel.height) {
          dimensions.expand(rowModel.number, rowModel.min, rowModel.number, rowModel.max);
        }
        rows.push(rowModel);
      }
    });

    model.merges = merges;
    return withSizes(model, this);
  }

  // for a file. See `_fileModel` of a table
  _modelWithoutRows() {
    const model = {
      id: this.id,
      name: this.name,
      dataValidations: this.dataValidations.model,
      properties: this.properties,
      state: this.state,
      pageSetup: this.pageSetup,
      headerFooter: this.headerFooter,
      rowBreaks: this.rowBreaks,
      views: this.views,
      autoFilter: this.autoFilter,
      media: this._media.map(medium => medium._model),
      sheetProtection: this.sheetProtection,
      tables: Object.values(this.tables).map(table => table._fileModel),
      pivotTables: this.pivotTables,
      conditionalFormattings: this.conditionalFormattings,
    };

    if (this._charts.length) model.charts = this._charts.map(chart => chart.model);

    // charts and more that came with a file. See ../xlsx/preserve-read.js
    if (this._preserved) {
      model.preserved = this._preserved;
      const copy = moves => moves.map(move => ({...move}));
      if (this._cellMoves) model.preserved = {...model.preserved, cellMoves: copy(this._cellMoves)};
      if (this._moves) model.preserved = {...model.preserved, moves: copy(this._moves)};
      if (this._places) model.preserved = {...model.preserved, places: this._places.map(lazy.Places.copyPlace)};
    }

    // =================================================
    // columns
    model.cols = Column.toModel(this.columns);

    // ==========================================================
    // Merges
    model.merges = [];
    _.each(this._merges, merge => {
      model.merges.push(merge.range);
    });
    // the cells do not say all about these
    if (this._wideMerges && this._wideMerges.size) {
      model.wideMerges = [...this._wideMerges.keys()].map(merge => merge.range);
    }

    return withSizes(model, this);
  }

  get _mergeIndex() {
    if (!this._mergeRanges) this._mergeRanges = new lazy.RangeIndex();
    return this._mergeRanges;
  }

  // All the rows. This is the live array
  get _rows() {
    if (this._lazy) {
      const source = this._lazy;
      this._lazy = null;
      source.makeAll(this, this._madeRows);
    }
    return this._madeRows;
  }

  set _rows(value) {
    this._madeRows = value;
    this._lazy = null;
  }

  // the row with this number, or undefined. Does not make the other rows
  _rowAt(number) {
    // the number may be a string
    const index = number - 1;
    const row = this._madeRows[index];
    if (row === undefined && this._lazy && this._lazy.has(index + 1)) {
      return (this._madeRows[index] = this._lazy.makeRow(this, index + 1));
    }
    return row;
  }

  _parseRows(model) {
    this._rows = [];
    const {lazy: source} = model.rows;
    if (source) {
      this._lazy = source;
      this._madeRows.length = source.lastRow;
      if (source.lastCol) this.getColumn(source.lastCol);
      return;
    }
    model.rows.forEach(rowModel => {
      const row = new Row(this, rowModel.number);
      this._rows[row.number - 1] = row;
      row.model = rowModel;
    });
  }

  _parseMergeCells(model) {
    const {_workbook: workbook} = this;
    let count = workbook._mergedCells || 0;
    this._isParsing = true;
    // `mergeCells` comes from a file, and `merges` from another worksheet
    _.each(model.mergeCells || model.merges, (merge, index) => {
      const range = new Range(merge);
      const isBig = range.count > MAX_MERGE || count + range.count > MAX_MERGED + (2 * index);
      if (!isBig) count += range.count;
      // Do not merge styles when importing an Excel file
      // since each cell may have different styles intentionally.
      this._mergeCellsInternal(range, true, isBig ? 0 : MAX_MERGE);
    });
    workbook._mergedCells = count;
    if (this._wideMerges) {
      const all = {top: 1, left: 1, bottom: Infinity, right: Infinity};
      this._eachCellIn(all, cell => this._joinWideMerge(cell));
    }
    this._isParsing = false;
  }

  // the notes that are where the file has no cell. The other cells have theirs
  _parseNotes(notes) {
    notes.forEach(note => {
      const [, letters, digits] = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(note.ref) || [];
      // past the last cell of a sheet
      if (!letters || letters.padStart(3) > 'XFD' || digits > 1048576) return;
      const {row, col} = colCache.decodeAddress(note.ref);
      const cell = this.getRow(row).getCell(col);
      if (!cell._comment) cell._setComment(lazy.Note.fromModel(note));
    });
  }

  // Gives the images the ids that they have in this workbook. Those of another workbook come with them
  _adoptMedia(media) {
    return media.map(model => {
      const imageId = this._adoptMedium(model);
      const {look: {svgId} = {}} = model;
      const newId = svgId === undefined ? undefined : this._adoptMedium({medium: model.svg, imageId: svgId});
      if (imageId === model.imageId && newId === svgId) return model;
      const look = newId === svgId ? model.look : {...model.look, svgId: newId};
      return Object.assign({}, model, {imageId}, look && {look});
    });
  }

  // The id of a picture in this workbook. A cell has pictures too, see ErrorValue
  _adoptMedium({medium, imageId}) {
    const {workbook} = this;
    if (!medium || !workbook || !workbook.media || workbook.media[imageId] === medium) return imageId;
    const index = workbook.media.indexOf(medium);
    if (index >= 0) return index;
    if (!workbook._adopted) workbook._adopted = new WeakMap();
    let id = workbook._adopted.get(medium);
    if (id === undefined || !workbook.media[id]) {
      id = workbook.addImage(medium);
      workbook._adopted.set(medium, id);
    }
    return id;
  }

  set model(value) {
    this._setModel(value, this._adoptMedia(value.media));
  }

  // `isFile` if nobody else has this model
  _setModel(value, media = value.media, isFile = false) {
    this.name = value.name;
    this._columns = Column.fromModel(this, value.cols);
    this._parseRows(value);

    this._parseMergeCells(value);
    if (value.notes) this._parseNotes(value.notes);
    this.dataValidations = new DataValidations(value.dataValidations);
    this.properties = value.properties;
    // the sheet that this model comes from has its own
    this.pageSetup = isFile ? value.pageSetup : value.pageSetup && PageSetupXform.copy(value.pageSetup);
    // a file may have none, and the user sets them one by one
    this.headerFooter = value.headerFooter || headerFooterOf();
    const rowBreaks = value.rowBreaks || [];
    this.rowBreaks = isFile ? rowBreaks : rowBreaks.map(pageBreak => ({...pageBreak}));
    this.views = value.views;
    this.autoFilter = value.autoFilter;
    this._media = media.map(medium => new lazy.Image(this, medium));
    this._charts = (value.charts || []).map(chart => lazy.Chart.fromModel(this, chart));
    this.sheetProtection = value.sheetProtection;
    if (value.tables.length) lazy.TableNames.forget(this.workbook);
    this.tables = value.tables.reduce((tables, table) => {
      if (lazy.LoadedTable.canLoad(table)) {
        tables[table.name] = new lazy.LoadedTable(this, table, isFile);
      } else {
        const t = new lazy.Table(this);
        // the sheet that this model comes from has its own rows and columns
        t.model = {...table};
        if (table.columns) t.model.columns = table.columns.map(column => ({...column}));
        if (table.rows) t.model.rows = table.rows.map(row => [...row]);
        if (table.style) t.model.style = {...table.style};
        tables[table.name] = t;
      }
      return tables;
    }, {});
    this.pivotTables = value.pivotTables;
    this.conditionalFormattings = value.conditionalFormattings && [...value.conditionalFormattings];
    this._preserved = value.preserved;
    this._fileCharts = undefined;
    // lists of its own: the model may be that of another sheet
    const {moves, cellMoves, places} = value.preserved || {};
    this._moves = moves && moves.map(move => ({...move}));
    this._cellMoves = cellMoves && cellMoves.map(move => ({...move}));
    this._places = places && places.map(lazy.Places.copyPlace);
  }
}

module.exports = Worksheet;
