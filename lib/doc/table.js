/* eslint-disable max-classes-per-file */
const colCache = require('../utils/col-cache');
const {toValid, toUnique} = require('./table-names');

class Column {
  // wrapper around column model, allowing access and manipulation
  constructor(table, column, index) {
    this.table = table;
    this.column = column;
    this.index = index;
  }

  _set(name, value) {
    this.table.cacheState();
    this.column[name] = value;
  }

  /* eslint-disable lines-between-class-members */
  get name() {
    return this.column.name;
  }
  set name(value) {
    this._set('name', value);
  }

  get filterButton() {
    return this.column.filterButton;
  }
  set filterButton(value) {
    this.table._touch();
    this.column.filterButton = value;
  }

  get style() {
    return this.column.style;
  }
  set style(value) {
    this.table._touch();
    this.column.style = value;
  }

  get width() {
    return this.column.width;
  }
  set width(value) {
    this._set('width', value);
  }

  get calculatedColumnFormula() {
    return this.column.calculatedColumnFormula;
  }
  set calculatedColumnFormula(value) {
    this._set('calculatedColumnFormula', value);
  }

  get totalsRowLabel() {
    return this.column.totalsRowLabel;
  }
  set totalsRowLabel(value) {
    this._set('totalsRowLabel', value);
  }

  get totalsRowFunction() {
    return this.column.totalsRowFunction;
  }
  set totalsRowFunction(value) {
    this._set('totalsRowFunction', value);
  }

  get totalsRowResult() {
    return this.column.totalsRowResult;
  }
  set totalsRowResult(value) {
    this._set('totalsRowResult', value);
  }

  get totalsRowFormula() {
    return this.column.totalsRowFormula;
  }
  set totalsRowFormula(value) {
    this._set('totalsRowFormula', value);
  }
  /* eslint-enable lines-between-class-members */
}

class Table {
  constructor(worksheet, table) {
    this.worksheet = worksheet;
    if (table) {
      this.table = table;
      // check things are ok first
      this.validate();

      this.store();
    }
  }

  getFormula(column) {
    // get the correct formula to apply to the totals row
    switch (column.totalsRowFunction) {
      case 'none':
        return null;
      case 'average':
        return `SUBTOTAL(101,${this.displayName}[${column.name}])`;
      case 'countNums':
        return `SUBTOTAL(102,${this.displayName}[${column.name}])`;
      case 'count':
        return `SUBTOTAL(103,${this.displayName}[${column.name}])`;
      case 'max':
        return `SUBTOTAL(104,${this.displayName}[${column.name}])`;
      case 'min':
        return `SUBTOTAL(105,${this.displayName}[${column.name}])`;
      case 'stdDev':
        return `SUBTOTAL(106,${this.displayName}[${column.name}])`;
      case 'var':
        return `SUBTOTAL(107,${this.displayName}[${column.name}])`;
      case 'sum':
        return `SUBTOTAL(109,${this.displayName}[${column.name}])`;
      case 'custom':
        return column.totalsRowFormula;
      default:
        throw new Error(`Invalid Totals Row Function: ${column.totalsRowFunction}`);
    }
  }

  get width() {
    // width of the table
    return this.table.columns.length;
  }

  get height() {
    // height of the table data
    return this.table.rows.length;
  }

  get filterHeight() {
    // height of the table data plus optional header row
    // a table without data has an empty row: Excel repairs one that has only a header
    return Math.max(this.height, 1) + (this.table.headerRow ? 1 : 0);
  }

  get tableHeight() {
    // full height of the table on the sheet
    return this.filterHeight + (this.table.totalsRow ? 1 : 0);
  }

  // The formulas have the name of the table, so it must be the right one before they are made
  _checkNames() {
    const {table, worksheet} = this;
    const taken = new Set();
    worksheet.workbook.worksheets.forEach(sheet => {
      Object.keys(sheet.tables).forEach(key => {
        const other = sheet.tables[key];
        // a new table takes the place of the one with the same name in the same sheet
        const isReplaced = sheet === worksheet && key === table.name;
        if (other !== this && !isReplaced) taken.add(`${other.displayName}`.toLowerCase());
      });
    });
    const {displayName} = this;
    const valid = toUnique(toValid(displayName), taken);
    if (valid !== displayName) {
      table.displayName = this._validName = valid;
    }

    // the names of the columns must be unique too
    const names = new Set(table.columns.map(({name}) => `${name}`.toLowerCase()));
    const seen = new Set();
    table.columns.forEach((column, i) => {
      if (!column.name) return;
      let name = `${column.name}`;
      if (seen.has(name.toLowerCase())) {
        name = toUnique(name, names);
        names.add(name.toLowerCase());
        // the user may have the same column twice
        table.columns[i] = {...column, name};
      }
      seen.add(name.toLowerCase());
    });
  }

  // `change` gives the table another name
  _rename(change) {
    const {table, worksheet} = this;
    const formulas = () => table.columns.map(column => (column.totalsRowFunction ? this.getFormula(column) : null));
    const before = formulas();
    change();
    if (!worksheet || !table.totalsRow || !table.tableRef) return;
    this._checkNames();
    const {bottom, left} = colCache.decode(table.tableRef);
    formulas().forEach((formula, j) => {
      const cell = worksheet.getCell(bottom, left + j);
      if (formula && formula !== before[j] && cell.formula === before[j]) {
        table.columns[j].totalsRowFormula = formula;
        cell.value = {formula, result: cell.result};
      }
    });
  }

  validate() {
    const {table} = this;
    // set defaults and check is valid
    const assign = (o, name, dflt) => {
      if (o[name] === undefined) {
        o[name] = dflt;
      }
    };
    assign(table, 'headerRow', true);
    assign(table, 'totalsRow', false);

    assign(table, 'style', {});
    assign(table.style, 'theme', 'TableStyleMedium2');
    assign(table.style, 'showFirstColumn', false);
    assign(table.style, 'showLastColumn', false);
    assign(table.style, 'showRowStripes', false);
    assign(table.style, 'showColumnStripes', false);

    const assert = (test, message) => {
      if (!test) {
        throw new Error(message);
      }
    };
    assert(table.ref, 'Table must have ref');
    assert(table.columns, 'Table must have column definitions');
    assert(table.rows, 'Table must have row definitions');

    table.tl = colCache.decodeAddress(table.ref);
    const {row, col} = table.tl;
    assert(row > 0, 'Table must be on valid row');
    assert(col > 0, 'Table must be on valid col');

    this._checkNames();

    const {width, filterHeight, tableHeight} = this;

    // autoFilterRef is a range that includes optional headers only
    table.autoFilterRef = colCache.encode(row, col, row + filterHeight - 1, col + width - 1);

    // tableRef is a range that includes optional headers and totals
    table.tableRef = colCache.encode(row, col, row + tableHeight - 1, col + width - 1);

    table.columns.forEach((column, i) => {
      assert(column.name, `Column ${i} must have a name`);
      if (i === 0) {
        assign(column, 'totalsRowLabel', 'Total');
      } else {
        assign(column, 'totalsRowFunction', 'none');
        column.totalsRowFormula = this.getFormula(column);
      }
    });
  }

  store() {
    // where the table needs to store table data, headers, footers in
    // the sheet...
    const assignStyle = (cell, style) => {
      if (style) {
        Object.keys(style).forEach(key => {
          cell.style[key] = style[key];
        });
      }
    };

    const {worksheet, table} = this;
    const {row, col} = table.tl;
    let count = 0;
    if (table.headerRow) {
      const r = worksheet.getRow(row + count++);
      table.columns.forEach((column, j) => {
        const {style, name} = column;
        const cell = r.getCell(col + j);
        cell.value = name;
        assignStyle(cell, style);
      });
    }
    table.rows.forEach(data => {
      const r = worksheet.getRow(row + count++);
      data.forEach((value, j) => {
        const cell = r.getCell(col + j);
        cell.value = value;

        assignStyle(cell, table.columns[j].style);
      });
    });
    if (!table.rows.length) count++;

    if (table.totalsRow) {
      const r = worksheet.getRow(row + count++);
      table.columns.forEach((column, j) => {
        const cell = r.getCell(col + j);
        if (j === 0) {
          cell.value = column.totalsRowLabel;
        } else {
          const formula = this.getFormula(column);
          if (formula) {
            cell.value = {
              formula: column.totalsRowFormula,
              result: column.totalsRowResult,
            };
          } else {
            cell.value = null;
          }
        }

        assignStyle(cell, column.style);
      });
    }
    this._setWidths(col);
  }

  // `before`: what the columns were, if the sheet has their widths
  _setWidths(left, before = []) {
    this.table.columns.forEach(({width}, j) => {
      if (width !== undefined && !(before[j] && before[j].width === width)) {
        this.worksheet.getColumn(left + j).width = width;
      }
    });
  }

  // something is new that needs no change of the cells
  _touch() {}

  load(worksheet) {
    // where the table will read necessary features from a loaded sheet
    const {table} = this;
    const {row, col} = table.tl;
    let count = 0;
    if (table.headerRow) {
      const r = worksheet.getRow(row + count++);
      table.columns.forEach((column, j) => {
        const cell = r.getCell(col + j);
        cell.value = column.name;
      });
    }
    table.rows.forEach(data => {
      const r = worksheet.getRow(row + count++);
      data.forEach((value, j) => {
        const cell = r.getCell(col + j);
        cell.value = value;
      });
    });

    if (table.totalsRow) {
      const r = worksheet.getRow(row + count++);
      table.columns.forEach((column, j) => {
        const cell = r.getCell(col + j);
        if (j === 0) {
          cell.value = column.totalsRowLabel;
        } else {
          const formula = this.getFormula(column);
          if (formula) {
            cell.value = {
              formula: column.totalsRowFormula,
              result: column.totalsRowResult,
            };
          }
        }
      });
    }
  }

  get model() {
    if (this._isMoved) this._readFormulas();
    return this.table;
  }

  set model(value) {
    this._isOwn = this._isMoved = false;
    this.table = value;
  }

  // The model with lists that no other table has: a user can give the same ones to two tables
  _ownModel() {
    if (!this._isOwn) {
      const {columns, rows} = this.table;
      this.table = {...this.table, columns: [...columns]};
      if (rows) this.table.rows = [...rows];
      this._isOwn = true;
    }
    return this.table;
  }

  // the same columns with other names or totals. A user can have given them to two tables
  _setColumns(columns) {
    this._ownModel().columns = columns;
  }

  // the table is in another place with its cells
  _setArea({top, left, bottom, right}) {
    const {table} = this;
    table.ref = colCache.encodeAddress(top, left);
    table.tl = colCache.decodeAddress(table.ref);
    table.tableRef = colCache.encode(top, left, bottom, right);
    table.autoFilterRef = colCache.encode(top, left, bottom - (table.totalsRow ? 1 : 0), right);
  }

  // workbook.moveFormulas has changed the cells (`_isMoved`): the rows follow when somebody needs them
  _readFormulas() {
    this._isMoved = false;
    const {rows, tl, headerRow} = this.table;
    if (!rows || !tl) return;
    const first = tl.row + (headerRow ? 1 : 0);
    rows.forEach((row, i) => {
      row.forEach((value, j) => {
        if (!value || !(value.formula || value.sharedFormula)) return;
        const cell = this.worksheet.findCell(first + i, tl.col + j);
        if (!cell || !cell.formula || cell.formula === value.formula) return;
        const {formula, result} = cell;
        if (rows[i] === row) rows[i] = [...row];
        rows[i][j] = value.shareType === 'array' ? cell.value : {formula, result};
      });
    });
  }

  // ================================================================
  // TODO: Mutating methods
  cacheState() {
    if (this._isMoved) this._readFormulas();
    if (!this._cache) {
      this._cache = {
        ref: this.ref,
        width: this.width,
        tableHeight: this.tableHeight,
      };
    }
  }

  commit() {
    // changes may have been made that might have on-sheet effects
    if (!this._cache) {
      return;
    }

    // check things are ok first
    this.validate();

    const ref = colCache.decodeAddress(this._cache.ref);
    if (this.ref !== this._cache.ref) {
      // wipe out whole table footprint at previous location
      for (let i = 0; i < this._cache.tableHeight; i++) {
        const row = this.worksheet.getRow(ref.row + i);
        for (let j = 0; j < this._cache.width; j++) {
          const cell = row.getCell(ref.col + j);
          cell.value = null;
        }
      }
    } else {
      // clear out below table if it has shrunk
      for (let i = this.tableHeight; i < this._cache.tableHeight; i++) {
        const row = this.worksheet.getRow(ref.row + i);
        for (let j = 0; j < this._cache.width; j++) {
          const cell = row.getCell(ref.col + j);
          cell.value = null;
        }
      }

      // clear out to right of table if it has lost columns
      for (let i = 0; i < this.tableHeight; i++) {
        const row = this.worksheet.getRow(ref.row + i);
        for (let j = this.width; j < this._cache.width; j++) {
          const cell = row.getCell(ref.col + j);
          cell.value = null;
        }
      }

      // the empty row of a table that has lost all its data
      if (!this.height) {
        const row = this.worksheet.getRow(ref.row + (this.table.headerRow ? 1 : 0));
        for (let j = 0; j < this.width; j++) {
          row.getCell(ref.col + j).value = null;
        }
      }
    }

    this.store();
    this._cache = null;
  }

  addRow(values, rowNumber) {
    // Add a row of data, either insert at rowNumber or append
    this.cacheState();

    if (rowNumber === undefined) {
      this.table.rows.push(values);
    } else {
      this.table.rows.splice(rowNumber, 0, values);
    }
  }

  removeRows(rowIndex, count = 1) {
    // Remove a rows of data
    this.cacheState();
    this.table.rows.splice(rowIndex, count);
  }

  getColumn(colIndex) {
    const column = this.table.columns[colIndex];
    return new Column(this, column, colIndex);
  }

  addColumn(column, values, colIndex) {
    // Add a new column, including column defn and values
    // Inserts at colNumber or adds to the right
    this.cacheState();

    if (colIndex === undefined) {
      this.table.columns.push(column);
      this.table.rows.forEach((row, i) => {
        row.push(values[i]);
      });
    } else {
      this.table.columns.splice(colIndex, 0, column);
      this.table.rows.forEach((row, i) => {
        row.splice(colIndex, 0, values[i]);
      });
    }
  }

  removeColumns(colIndex, count = 1) {
    // Remove a column with data
    this.cacheState();

    const lost = [...this.table.columns].splice(colIndex, count).map(({name}) => `${name}`);
    if (lost.length) this.worksheet.workbook._rememberLoss(this, lost);
    this.table.columns.splice(colIndex, count);
    this.table.rows.forEach(row => {
      row.splice(colIndex, count);
    });
  }

  _assign(target, prop, value) {
    this.cacheState();
    target[prop] = value;
  }

  /* eslint-disable lines-between-class-members */
  get ref() {
    return this.table.ref;
  }
  set ref(value) {
    this._assign(this.table, 'ref', value);
  }

  get name() {
    return this.table.name;
  }
  set name(value) {
    this._rename(() => {
      // a name that was made from the old one
      if (this._validName && this.table.displayName === this._validName) delete this.table.displayName;
      this.table.name = value;
    });
  }

  get displayName() {
    return this.table.displayName || this.table.name;
  }
  set displayName(value) {
    this._rename(() => {
      this.table.displayName = value;
    });
  }

  get headerRow() {
    return this.table.headerRow;
  }
  set headerRow(value) {
    this._assign(this.table, 'headerRow', value);
  }

  get totalsRow() {
    return this.table.totalsRow;
  }
  set totalsRow(value) {
    this._assign(this.table, 'totalsRow', value);
  }

  get columns() {
    return this.table.columns;
  }
  set columns(value) {
    this._assign(this.table, 'columns', value);
  }

  get rows() {
    if (this._isMoved) this._readFormulas();
    return this.table.rows;
  }
  set rows(value) {
    this._assign(this.table, 'rows', value);
  }

  // a table of a file can have no style
  get style() {
    if (!this.table.style) this.table.style = {};
    return this.table.style;
  }
  set style(value) {
    this.table.style = value;
  }

  get theme() {
    return this.style.theme;
  }
  set theme(value) {
    this.style.theme = value;
  }

  get showFirstColumn() {
    return this.style.showFirstColumn;
  }
  set showFirstColumn(value) {
    this.style.showFirstColumn = value;
  }

  get showLastColumn() {
    return this.style.showLastColumn;
  }
  set showLastColumn(value) {
    this.style.showLastColumn = value;
  }

  get showRowStripes() {
    return this.style.showRowStripes;
  }
  set showRowStripes(value) {
    this.style.showRowStripes = value;
  }

  get showColumnStripes() {
    return this.style.showColumnStripes;
  }
  set showColumnStripes(value) {
    this.style.showColumnStripes = value;
  }
  /* eslint-enable lines-between-class-members */
}

module.exports = Table;
