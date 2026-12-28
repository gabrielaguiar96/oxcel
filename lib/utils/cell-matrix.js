const _ = require('./under-dash');
const colCache = require('./col-cache');

// a name can have one cell in the last row, and each method of an array asks for all the rows before it
const isMostlyEmpty = sheet => {
  const {length} = sheet;
  if (length <= 100) return false;
  // some rows all over the sheet tell
  let count = 0;
  for (let i = 1; i <= 16; i++) if (sheet[Math.floor((length * i) / 17)]) count++;
  return count < 3;
};

const eachRow = (sheet, callback) => {
  if (isMostlyEmpty(sheet)) Object.keys(sheet).forEach(key => callback(sheet[key], +key));
  else sheet.forEach(callback);
};

const someRow = (sheet, test) => (isMostlyEmpty(sheet) ? Object.values(sheet) : sheet).some(test);
// a row can be there without a cell
const isFilled = sheet => someRow(sheet, row => row && row.some(Boolean));

// what `splice` does, for a sheet with few rows
const moveRows = (sheet, start, numDelete, numInsert) => {
  const next = [];
  Object.keys(sheet).forEach(key => {
    const row = +key;
    if (row < start) next[row] = sheet[row];
    else if (row >= start + numDelete && row + numInsert - numDelete <= 1048576) {
      next[row + numInsert - numDelete] = sheet[row];
    }
  });
  return next;
};

class CellMatrix {
  constructor(template) {
    this.template = template;
    // the names of the sheets come from the file: one can be __proto__
    this.sheets = Object.create(null);
    // the ones that are too big to have each cell in `sheets`: {sheetName, top, left, bottom, right}
    this.ranges = [];
  }

  get isEmpty() {
    return !this.ranges.length && !Object.values(this.sheets).some(isFilled);
  }

  // true if it can have cells in the rows or columns that a change takes away
  hasCellsIn(sheetName, {axis, start, removed}) {
    if (!removed) return false;
    if (this.ranges.length) return true;
    const sheet = this.sheets[sheetName];
    if (!sheet) return false;
    const end = start + removed;
    if (axis === 'column') return someRow(sheet, row => row && row.slice(start, end).some(Boolean));
    // `slice` takes long for a list with holes, and a script may take away rows one by one
    if (removed > 100) return isFilled(sheet.slice(start, end));
    for (let i = start; i < end; i++) if (sheet[i] && sheet[i].some(Boolean)) return true;
    return false;
  }

  // true if some of its cells go away, or there are new rows or columns between two of them
  isCut(sheetName, change) {
    const {axis, start, inserted} = change;
    if (this.hasCellsIn(sheetName, change)) return true;
    if (!inserted) return false;
    const [first, last] = axis === 'row' ? ['top', 'bottom'] : ['left', 'right'];
    const ranges = this.ranges.filter(range => range.sheetName === sheetName);
    if (ranges.some(range => range[first] < start && range[last] >= start)) return true;
    const sheet = this.sheets[sheetName] || [];
    if (axis === 'column') return someRow(sheet, row => row && row[start - 1] && row[start]);
    const [above, below] = [sheet[start - 1] || [], sheet[start] || []];
    return above.some((cell, col) => cell && below[col]);
  }

  addRange({sheetName, top, left, bottom, right}) {
    this.ranges.push({sheetName, top, left, bottom, right});
  }

  findRange({sheetName, row, col}) {
    return this.ranges.find(
      range =>
        range.sheetName === sheetName &&
        range.top <= row &&
        range.bottom >= row &&
        range.left <= col &&
        range.right >= col
    );
  }

  // changes each range of a sheet for the ranges that `split` gives
  _splitRanges(sheetName, split) {
    const ranges = [];
    this.ranges.forEach(range => {
      if (range.sheetName !== sheetName) {
        ranges.push(range);
        return;
      }
      split(range).forEach(part => {
        const one = {...range, ...part};
        if (one.top <= one.bottom && one.left <= one.right) ranges.push(one);
      });
    });
    this.ranges = ranges;
  }

  // the same as `splice` for the cells of a range. `first` and `last` are the names of its edges,
  // and no edge goes over `max`. What comes in the middle is a part of the range, if nothing went away
  _spliceRanges(sheetName, start, numDelete, numInsert, [first, last, max]) {
    if (!this.ranges.length) return;
    const end = start + numDelete;
    const move = numInsert - numDelete;
    this._splitRanges(sheetName, range => {
      // whole columns and rows stay whole
      if (range[first] === 1 && range[last] === max) return [range];
      const before = {[first]: range[first], [last]: Math.min(range[last], start - 1)};
      const after = {
        [first]: Math.max(range[first], end) + move,
        [last]: Math.min(range[last] + move, max),
      };
      const isOne = before[first] <= before[last] && (!numDelete || before[last] + 1 === after[first]);
      return isOne && after[first] <= after[last]
        ? [{[first]: before[first], [last]: after[last]}]
        : [before, after];
    });
  }

  addCell(addressStr) {
    this.addCellEx(colCache.decodeEx(addressStr));
  }

  getCell(addressStr) {
    return this.findCellEx(colCache.decodeEx(addressStr), true);
  }

  findCell(addressStr) {
    return this.findCellEx(colCache.decodeEx(addressStr), false);
  }

  findCellAt(sheetName, rowNumber, colNumber) {
    const sheet = this.sheets[sheetName];
    const row = sheet && sheet[rowNumber];
    return row && row[colNumber];
  }

  addCellEx(address) {
    if (address.top) {
      for (let row = address.top; row <= address.bottom; row++) {
        for (let col = address.left; col <= address.right; col++) {
          this.getCellAt(address.sheetName, row, col);
        }
      }
    } else {
      this.findCellEx(address, true);
    }
  }

  getCellEx(address) {
    return this.findCellEx(address, true);
  }

  findCellEx(address, create) {
    if (this.ranges.length && this.findRange(address)) return address;
    const sheet = this.findSheet(address, create);
    const row = this.findSheetRow(sheet, address, create);
    return this.findRowCell(row, address, create);
  }

  getCellAt(sheetName, rowNumber, colNumber) {
    const sheet = this.sheets[sheetName] || (this.sheets[sheetName] = []);
    const row = sheet[rowNumber] || (sheet[rowNumber] = []);
    const cell =
      row[colNumber] ||
      (row[colNumber] = {
        sheetName,
        address: colCache.n2l(colNumber) + rowNumber,
        row: rowNumber,
        col: colNumber,
      });
    return cell;
  }

  removeCellEx(address) {
    if (this.ranges.length) {
      const {sheetName, row, col} = address;
      this._splitRanges(sheetName, range => {
        const {top, left, bottom, right} = range;
        if (row < top || row > bottom || col < left || col > right) return [range];
        return [
          {bottom: row - 1},
          {top: row, bottom: row, right: col - 1},
          {top: row, bottom: row, left: col + 1},
          {top: row + 1},
        ];
      });
    }
    const sheet = this.findSheet(address);
    if (!sheet) {
      return;
    }
    const row = this.findSheetRow(sheet, address);
    if (!row) {
      return;
    }
    delete row[address.col];
  }

  forEachInSheet(sheetName, callback) {
    const sheet = this.sheets[sheetName];
    if (sheet) {
      eachRow(sheet, (row, rowNumber) => {
        if (row) {
          row.forEach((cell, colNumber) => {
            if (cell) {
              callback(cell, rowNumber, colNumber);
            }
          });
        }
      });
    }
  }

  forEach(callback) {
    _.each(this.sheets, (sheet, sheetName) => {
      this.forEachInSheet(sheetName, callback);
    });
  }

  map(callback) {
    const results = [];
    this.forEach(cell => {
      results.push(callback(cell));
    });
    return results;
  }

  findSheet(address, create) {
    const name = address.sheetName;
    if (this.sheets[name]) {
      return this.sheets[name];
    }
    if (create) {
      return (this.sheets[name] = []);
    }
    return undefined;
  }

  findSheetRow(sheet, address, create) {
    const {row} = address;
    if (sheet && sheet[row]) {
      return sheet[row];
    }
    if (create) {
      return (sheet[row] = []);
    }
    return undefined;
  }

  findRowCell(row, address, create) {
    const {col} = address;
    if (row && row[col]) {
      return row[col];
    }
    if (create) {
      return (row[col] = this.template
        ? Object.assign(address, JSON.parse(JSON.stringify(this.template)))
        : address);
    }
    return undefined;
  }

  // `spliceRows` for a sheet with few cells, as almost each name has: all that there is to do, at once. Gives true if some
  // of them went away, or undefined if it is not such a sheet, and then nothing has changed
  moveFewRows(sheetName, {start, removed, inserted}) {
    const sheet = this.sheets[sheetName];
    if (!sheet || this.ranges.length) return undefined;
    if (sheet.length <= start) return false;
    // see `spliceRows` for new rows in the middle
    if (!isMostlyEmpty(sheet) || (!removed && sheet[start - 1] && sheet[start])) return undefined;
    const move = inserted - removed;
    const next = [];
    let losesCells = false;
    Object.keys(sheet).forEach(key => {
      const cells = sheet[key];
      const row = +key;
      if (!cells) return;
      if (row < start) next[row] = cells;
      else if (row < start + removed) losesCells = losesCells || cells.some(Boolean);
      else if (row + move <= 1048576) {
        next[row + move] = cells;
        cells.forEach((cell, col) => {
          if (!cell) return;
          cell.row = row + move;
          cell.address = colCache.n2l(col) + cell.row;
        });
      }
    });
    this.sheets[sheetName] = next;
    return losesCells;
  }

  spliceRows(sheetName, start, numDelete, numInsert) {
    const sheet = this.sheets[sheetName];
    if (sheet) {
      const [before, after] = [sheet[start - 1], sheet[start]];
      if (isMostlyEmpty(sheet)) {
        this.sheets[sheetName] = moveRows(sheet, start, numDelete, numInsert);
      } else {
        const inserts = [];
        for (let i = 0; i < numInsert; i++) {
          inserts.push([]);
        }
        sheet.splice(start, numDelete, ...inserts);
        if (sheet.length > 1048577) sheet.length = 1048577;
      }
      // new rows in the middle are a part of what is above and below them
      if (!numDelete && before && after) {
        before.forEach((cell, col) => {
          for (let i = 0; cell && after[col] && i < numInsert; i++) this.getCellAt(sheetName, start + i, col);
        });
      }
    }
    this._spliceRanges(sheetName, start, numDelete, numInsert, ['top', 'bottom', 1048576]);
  }

  spliceColumns(sheetName, start, numDelete, numInsert) {
    const sheet = this.sheets[sheetName];
    if (sheet) {
      const inserts = [];
      for (let i = 0; i < numInsert; i++) {
        inserts.push(null);
      }
      eachRow(sheet, (row, rowNumber) => {
        if (!row) return;
        const isInside = !numDelete && row[start - 1] && row[start];
        row.splice(start, numDelete, ...inserts);
        if (row.length > 16385) row.length = 16385;
        for (let i = 0; isInside && i < numInsert; i++) this.getCellAt(sheetName, rowNumber, start + i);
      });
    }
    this._spliceRanges(sheetName, start, numDelete, numInsert, ['left', 'right', 16384]);
  }
}

module.exports = CellMatrix;
