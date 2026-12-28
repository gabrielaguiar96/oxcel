// A table of a file. The file has its place and its columns, and the values are in the cells: they
// are read when somebody asks for the rows. `commit` changes only the cells that must change, so
// that the others keep what a table does not know: their styles, notes, texts with format.
const colCache = require('../utils/col-cache');
const {moveFormula, isRelative, mapCells} = require('../utils/move-formula');
const {parseArea, MAX_ROW, MAX_COL} = require('./data-validations');
const Cell = require('./cell');
const Table = require('./table');

// empty cells that a table may have, and nothing in the file says that they are there
const MAX_EMPTY = 10000000;

const isObject = value => typeof value === 'object' && value !== null;
const isFormula = value => isObject(value) && !!(value.formula || value.sharedFormula);

// a formula comes from a cell as a new object, and changes in it do not reach the cell
const snapshot = value => (isFormula(value) ? {...value} : value);
const isSame = (value, before) => {
  if (value === before) return true;
  if (!isFormula(value) || !isFormula(before)) return false;
  return ['formula', 'sharedFormula', 'result', 'ref', 'shareType'].every(key => value[key] === before[key]);
};

const styleOf = cell => {
  if (!cell) return {};
  return cell._style instanceof Cell.SharedStyle ? cell._style : {...cell._style};
};

const isInside = ({top, left, bottom, right}, row, col) => row >= top && row <= bottom && col >= left && col <= right;
const encode = ({top, left, bottom, right}) => colCache.encode(top, left, bottom, right);

// The rows of a table, the same functions for all of them: V8 keeps an object with a getter of its own, and all that the
// getter knows, until its slow garbage collection comes
const OWNER = Symbol('owner');
const ROWS = {
  get() {
    return this[OWNER]._readRows();
  },
  set(rows) {
    this[OWNER]._readRows();
    this[OWNER]._rows = rows;
  },
  configurable: true,
};

class LoadedTable extends Table {
  // true if the model comes from a file, and there is a place for all its parts
  static canLoad(model) {
    if (Object.prototype.propertyIsEnumerable.call(model, 'rows') || !model.columns || !model.columns.length) {
      return false;
    }
    const area = parseArea(model.tableRef || '');
    if (!area || area.left + model.columns.length - 1 > MAX_COL) return false;
    return area.bottom - area.top + 1 >= (model.headerRow ? 1 : 0) + (model.totalsRow ? 1 : 0);
  }

  // `isFile`: nobody else has the model, so its copy can wait until somebody looks. A workbook can have many tables
  constructor(worksheet, model, isFile) {
    super(worksheet);
    this._model = model;
    if (!isFile) this._make();
  }

  get table() {
    if (this._model) this._make();
    return this._table;
  }

  set table(table) {
    this._table = table;
  }

  // if nobody has looked at the table, the file gets what came with the other one
  get _fileModel() {
    return this._model || this.model;
  }

  // what the sheet has now, see _remember
  get _now() {
    if (this._model) this._make();
    return this._place;
  }

  _make() {
    const {_model: model} = this;
    this._model = undefined;
    // another sheet can have the same model
    const table = {...model, columns: model.columns.map(column => ({...column}))};
    if (model.style) table.style = {...model.style};
    // these are not in the model, as in ExcelJS
    Object.defineProperties(table, {
      ref: {value: undefined, writable: true, configurable: true},
      [OWNER]: {value: this},
      rows: ROWS,
    });
    this.table = table;
    const {top, left, bottom} = parseArea(table.tableRef);
    this._remember({top, left, bottom, right: left + table.columns.length - 1});
  }

  _remember(area) {
    const {table} = this;
    table.ref = colCache.encodeAddress(area.top, area.left);
    this._place = {
      area,
      first: area.top + (table.headerRow ? 1 : 0),
      last: area.bottom - (table.totalsRow ? 1 : 0),
      headerRow: table.headerRow,
      totalsRow: table.totalsRow,
      displayName: this.displayName,
      columns: table.columns.map(column => ({column, ...column})),
    };
    this._rows = undefined;
    this._cache = null;
  }

  // it has its own model, and reads the rows from the cells
  _ownModel() {
    return this.table;
  }

  // it knows its columns by their objects, and there can be changes that are not in the cells yet
  _setColumns(columns) {
    this.table.columns.forEach((column, j) => {
      if (columns[j] === column) return;
      Object.keys(column).forEach(key => delete column[key]);
      Object.assign(column, columns[j]);
    });
  }

  _setArea(area) {
    const {table} = this;
    table.tableRef = encode(area);
    if (table.autoFilterRef) {
      table.autoFilterRef = encode({...area, bottom: area.bottom - (table.totalsRow ? 1 : 0)});
    }
    this._remember(area);
  }

  cacheState() {
    this._cache = true;
  }

  _touch() {
    this.cacheState();
  }

  get height() {
    return this.table.rows.length;
  }

  _checkSize() {
    const {area, first, last} = this._now;
    const width = area.right - area.left + 1;
    const size = (last - first + 1) * width;
    if (size <= MAX_EMPTY) return;
    let filled = 0;
    for (let r = first; r <= last; r++) {
      const row = this.worksheet.findRow(r);
      if (row) filled += Math.min(row.actualCellCount, width);
    }
    // real tables have holes too
    if (size > MAX_EMPTY + (filled * 20)) {
      throw new Error(`The table ${this.name} has too many cells: ${this.table.tableRef}`);
    }
  }

  _readRows() {
    if (this._rows) return this._rows;
    this._checkSize();
    const {area, first, last, columns} = this._now;
    const rows = [];
    const {left} = area;
    const read = values => columns.map((_, j) => (values[left + j] === undefined ? null : values[left + j]));
    for (let r = first; r <= last; r++) {
      const row = this.worksheet.findRow(r);
      rows.push(read(row ? row.values : []));
    }
    // the row that a table without data has
    if (rows.length === 1 && rows[0].every(value => value === null)) rows.length = 0;
    this._rows = rows;
    this._before = new Map(rows.map((row, i) => [row, {row: first + i, values: row.map(snapshot)}]));
    return rows;
  }

  // where the table must be now. Throws if it cannot be there
  _newArea() {
    const {table, worksheet, _now: now} = this;
    if (!table.ref) throw new Error('Table must have ref');
    table.columns.forEach((column, i) => {
      if (!column.name) throw new Error(`Column ${i} must have a name`);
    });
    const {row: top, col: left} = colCache.decodeAddress(table.ref);
    if (!(top > 0)) throw new Error('Table must be on valid row');
    if (!(left > 0)) throw new Error('Table must be on valid col');
    const area = {top, left, bottom: top + this.tableHeight - 1, right: left + this.width - 1};

    const noSpace = reason => {
      throw new Error(`There is no space for the table ${this.name}: ${reason}`);
    };
    if (area.bottom > MAX_ROW || area.right > MAX_COL) noSpace('the sheet ends there');
    if (encode(area) === encode(now.area)) return area;
    worksheet.getTables().forEach(other => {
      const place = other !== this && other.table && parseArea(other.table.tableRef || '');
      if (!place) return;
      const isOver = ({top: t, left: l, bottom, right}) =>
        place.top <= bottom && place.bottom >= t && place.left <= right && place.right >= l;
      if (isOver(area) && !isOver(now.area)) noSpace(`the table ${other.name} is there`);
    });
    for (let r = area.top; r <= area.bottom; r++) {
      const row = worksheet.findRow(r);
      for (let c = area.left; row && c <= area.right; c++) {
        if (row._isFilled(c - 1) && !isInside(now.area, r, c)) {
          noSpace(`${colCache.encodeAddress(r, c)} is not empty`);
        }
      }
    }
    return area;
  }

  // Where each row and column of the table goes, for the formulas that look at them
  _makeMap(area, rowSources, colSources) {
    const {_now: now} = this;
    const {top, left, bottom, right} = now.area;
    const rowTo = new Map();
    const colTo = new Map();
    const first = area.top + (this.table.headerRow ? 1 : 0);
    if (now.headerRow && this.table.headerRow) rowTo.set(top, area.top);
    rowSources.forEach((source, k) => source && rowTo.set(source, first + k));
    // the empty row of a table without data
    if ((!rowSources.length || !this._before.size) && now.first <= now.last) rowTo.set(now.first, first);
    if (now.totalsRow && this.table.totalsRow) rowTo.set(bottom, area.bottom);
    colSources.forEach((source, j) => source && colTo.set(source, area.left + j));

    // for the start of a range that is not there now, the next one. For its end, the one before
    const makeFind = (to, from, until) => {
      const next = [];
      const previous = [];
      let found;
      for (let i = from; i <= until; i++) {
        if (to.has(i)) found = to.get(i);
        previous[i - from] = found;
      }
      found = undefined;
      for (let i = until; i >= from; i--) {
        if (to.has(i)) found = to.get(i);
        next[i - from] = found;
      }
      return (i, side) => {
        if (to.has(i)) return to.get(i);
        if (side === 'start') return next[i - from];
        return side === 'end' ? previous[i - from] : undefined;
      };
    };
    let isMoved = false;
    for (let r = top; r <= bottom && !isMoved; r++) isMoved = rowTo.get(r) !== r;
    for (let c = left; c <= right && !isMoved; c++) isMoved = colTo.get(c) !== c;
    if (!isMoved) return undefined;
    const findRow = makeFind(rowTo, top, bottom);
    const findCol = makeFind(colTo, left, right);
    return (row, col, side) => {
      if (!isInside(now.area, row, col)) return {row, col};
      const to = {row: findRow(row, side), col: findCol(col, side)};
      return to.row && to.col ? to : undefined;
    };
  }

  // The formulas that are other ones when the cells have moved: a Map, cell => value
  _moveFormulas(map, isOverwritten) {
    const {worksheet, _now: now} = this;
    const {top, left, bottom, right} = now.area;
    const moved = new Map();
    const shared = [];
    const masters = new Set();
    let mustExpand = false;
    let isWider = false;
    const move = formula => (map && formula ? mapCells(formula, worksheet.name, map) : formula);

    for (let r = top; r <= bottom; r++) {
      const row = worksheet.findRow(r);
      const values = row ? row.values : [];
      for (let c = left; c <= right; c++) {
        const value = values[c];
        if (isFormula(value)) {
          const cell = row.findCell(c);
          const {formula} = cell;
          const changed = move(formula);
          const to = map ? map(r, c) : {row: r, col: c};
          const isAway = !to || to.row !== r || to.col !== c;
          if (value.shareType === 'array') {
            const ref = move(value.ref);
            if (changed !== formula || ref !== value.ref) moved.set(cell, {...value, formula: changed, ref});
          } else if (value.sharedFormula || value.shareType) {
            shared.push({cell, value: {formula: changed, result: value.result}});
            if (isAway || changed !== formula || isOverwritten(r, c)) mustExpand = true;
            if (value.formula) {
              masters.add(cell.address);
              const ref = parseArea(value.ref || '');
              const isWithin =
                ref && isInside(now.area, ref.top, ref.left) && isInside(now.area, ref.bottom, ref.right);
              if (!isWithin) isWider = true;
            }
          } else if (changed !== formula) {
            moved.set(cell, {formula: changed, result: value.result});
          }
        }
      }
    }
    if (!mustExpand) return moved;
    // a shared formula has one cell with the text, and the others depend on its place
    shared.forEach(({cell, value}) => value.formula && moved.set(cell, value));
    if (masters.size && isWider) {
      worksheet.eachRow((row, r) => {
        row.values.forEach((value, c) => {
          if (!isObject(value) || !masters.has(value.sharedFormula) || isInside(now.area, r, c)) return;
          const cell = row.findCell(c);
          // as in spliceRows, a formula out of the table does not change
          moved.set(cell, {formula: cell.formula, result: value.result});
        });
      });
    }
    return moved;
  }

  // the formula of a row that the user has copied: a shared one belongs to its place
  _ownValue(value, row, col) {
    if (!isFormula(value) || value.shareType === 'array') return value;
    if (value.shareType) return {formula: value.formula, result: value.result};
    const master = value.sharedFormula && this.worksheet.findCell(value.sharedFormula);
    if (!master || !master.formula) return value;
    return {formula: moveFormula(master.formula, row - master.row, col - master.col), result: value.result};
  }

  commit() {
    if (!this._cache && !this._rows) return;
    const {table, worksheet, _now: now} = this;
    const {rows, columns} = table;
    const area = this._newArea();

    // what each row and column was: its number in the sheet, or undefined if it is new
    const places = new Map(now.columns.map(({column}, j) => [column, j]));
    const colBefore = columns.map(column => now.columns[places.get(column)]);
    const colSources = columns.map(column => (places.has(column) ? now.area.left + places.get(column) : undefined));
    const used = new Set();
    const before = rows.map(row => {
      const found = this._before.get(row);
      if (!found || used.has(row)) return undefined;
      used.add(row);
      return found;
    });
    const rowSources = before.map(found => found && found.row);
    this._checkNames();

    const map = this._makeMap(area, rowSources, colSources);
    const overwritten = new Set();
    const isKept = (k, j) =>
      before[k] && colBefore[j] && isSame(rows[k][j], before[k].values[colSources[j] - now.area.left]);
    rows.forEach((row, k) =>
      columns.forEach((_, j) => {
        if (before[k] && colBefore[j] && !isKept(k, j)) overwritten.add(`${rowSources[k]},${colSources[j]}`);
      })
    );
    const formulas = this._moveFormulas(map, (r, c) => overwritten.has(`${r},${c}`));

    // First make all the changes, then write them: cells go to places where others still are
    const changes = [];
    // `from` is the cell that goes to this place, `like` the one that has the style of a new cell
    const put = (row, col, from, like, value, j) => {
      const cell = from && worksheet.findCell(from.row, from.col);
      const isHere = from && from.row === row && from.col === col;
      const {style} = columns[j];
      const hasStyle = !!style && (!colBefore[j] || colBefore[j].style !== style);
      if (value === undefined && cell) value = formulas.has(cell) ? formulas.get(cell) : cell.value;
      const isSameValue = cell ? isSame(value, cell.value) && !formulas.has(cell) : value === undefined;
      if (isHere && !hasStyle && isSameValue) return;
      const change = {row, col, value: value === undefined ? null : value};
      if (!isHere) {
        change.style = styleOf(cell || (like && worksheet.findCell(like.row, like.col)));
        change.comment = cell && cell._comment;
      } else if (hasStyle) {
        change.style = styleOf(cell);
      }
      if (hasStyle) change.style = {...change.style, ...style};
      changes.push(change);
    };
    const at = (row, j) => (row && colSources[j] ? {row, col: colSources[j]} : undefined);

    if (table.headerRow) {
      const clean = text => `${text}`.replace(/\r\n?/g, '\n');
      columns.forEach((column, j) => {
        const from = at(now.headerRow && now.area.top, j);
        const cell = from && worksheet.findCell(from.row, from.col);
        // Excel repairs a file if the cell says something else
        const isRight = cell && clean(cell.text) === clean(column.name);
        put(area.top, area.left + j, from, undefined, isRight ? undefined : column.name, j);
      });
    }

    const first = area.top + (table.headerRow ? 1 : 0);
    // a new row looks like the one above it
    const likes = [];
    let like = rowSources.find(Boolean) || (now.first <= now.last ? now.first : undefined);
    rowSources.forEach((source, k) => {
      like = source || like;
      likes[k] = like;
    });
    rows.forEach((row, k) =>
      columns.forEach((column, j) => {
        const [r, c] = [first + k, area.left + j];
        let value;
        if (!isKept(k, j)) {
          value = this._ownValue(row[j], r, c);
          const formula = column.calculatedColumnFormula;
          const canFill = formula && !column.calculatedColumnArray && !isRelative(formula);
          if (value === undefined) value = canFill ? {formula} : null;
        }
        put(r, c, at(rowSources[k], j), at(likes[k], j), value, j);
      })
    );
    if (!rows.length) columns.forEach((_, j) => put(first, area.left + j, undefined, at(like, j), null, j));

    if (table.totalsRow) {
      const hasTotals = now.totalsRow || columns.some(column => column.totalsRowLabel || column.totalsRowFunction);
      columns.forEach((column, j) => {
        const from = at(now.totalsRow && now.area.bottom, j);
        const old = from && colBefore[j];
        const isKeptTotal =
          old &&
          this.displayName === now.displayName &&
          ['name', 'totalsRowLabel', 'totalsRowFunction', 'totalsRowFormula', 'totalsRowResult'].every(
            key => column[key] === old[key]
          );
        let value;
        if (isKeptTotal) {
          const cell = worksheet.findCell(from.row, from.col);
          value = cell && (formulas.get(cell) || cell.value);
          if (isFormula(value)) {
            if (column.totalsRowFormula === cell.formula) column.totalsRowFormula = value.formula;
            // the sum of other rows
            if (changes.length) {
              value = {...value};
              delete value.result;
            }
          }
        } else if (column.totalsRowFunction && column.totalsRowFunction !== 'none') {
          value = {formula: this.getFormula(column), result: column.totalsRowResult};
        } else {
          if (!hasTotals && j === 0) column.totalsRowLabel = 'Total';
          value = column.totalsRowLabel === undefined ? null : column.totalsRowLabel;
        }
        put(area.bottom, area.left + j, from, undefined, value, j);
      });
    }

    for (let r = now.area.top; r <= now.area.bottom; r++) {
      for (let c = now.area.left; c <= now.area.right; c++) {
        if (!isInside(area, r, c) && worksheet.findCell(r, c)) changes.push({row: r, col: c, value: null, style: {}});
      }
    }
    formulas.forEach((value, cell) => {
      if (!isInside(now.area, cell.row, cell.col)) changes.push({row: cell.row, col: cell.col, value});
    });

    changes.forEach(({row, col, value, style, comment}) => {
      const cell = worksheet.getCell(row, col);
      cell.value = value;
      if (style) {
        cell.style = style;
        cell._setComment(comment);
      }
    });
    this._setWidths(area.left, colBefore);

    table.tableRef = encode(area);
    if (table.autoFilterRef || columns.some(column => column.filterButton)) {
      table.autoFilterRef = encode({...area, bottom: area.bottom - (table.totalsRow ? 1 : 0)});
    }
    this._remember(area);
  }
}

module.exports = LoadedTable;
