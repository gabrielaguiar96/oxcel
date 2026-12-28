/* eslint-disable max-classes-per-file, no-bitwise, no-mixed-operators */
// Finds a range that touches another one, without a look at all of them. A sheet can have
// many thousands of merged cells, and a file can say that each has a million rows.
//
// The sheet is cut into blocks of 64 columns, and of 64, 4096 or 262144 rows. A range goes to the
// blocks that it touches, on the level where these are few.
const COLUMN_BITS = 6;
const LEVELS = [6, 12, 18]; // bits of the rows
const PER_ROW = 512; // more than the blocks in a row: 256 and the one below
const WIDE = PER_ROW - 1; // the place for ranges of more than 1024 columns

// the first of a list that has a cell in common with these. No function for each look: a sheet that merges many cells
// looks three times for each of them
const findIn = (list, top, left, bottom, right) => {
  for (let i = 0; i < list.length; i++) {
    const one = list[i];
    if (one.top <= bottom && one.bottom >= top && one.left <= right && one.right >= left) return one;
  }
  return undefined;
};

class Level {
  constructor(bits) {
    this.bits = bits;
    this.blocks = new Map(); // place => ranges
    this.counts = new Uint32Array(PER_ROW); // how many are in each column of blocks
  }

  // calls `use` for the places of a range
  _each(range, use) {
    const {bits} = this;
    const first = range.top >>> bits;
    const last = range.bottom >>> bits;
    for (let row = first; row <= last; row++) {
      if (range.right - range.left >= 1024) {
        use(row * PER_ROW + WIDE, WIDE);
        continue;
      }
      for (let column = range.left >>> COLUMN_BITS; column <= range.right >>> COLUMN_BITS; column++) {
        use(row * PER_ROW + column, column);
      }
    }
  }

  _put(range, place, column) {
    const list = this.blocks.get(place);
    if (list) list.push(range);
    else this.blocks.set(place, [range]);
    this.counts[column]++;
  }

  add(range) {
    const {top, left, bottom, right} = range;
    // most are in one block
    if (top >>> this.bits === bottom >>> this.bits && left >>> COLUMN_BITS === right >>> COLUMN_BITS) {
      this._put(range, (top >>> this.bits) * PER_ROW + (left >>> COLUMN_BITS), left >>> COLUMN_BITS);
    } else {
      this._each(range, (place, column) => this._put(range, place, column));
    }
  }

  remove(range) {
    this._each(range, (place, column) => {
      const list = this.blocks.get(place);
      list.splice(list.indexOf(range), 1);
      if (!list.length) this.blocks.delete(place);
      this.counts[column]--;
    });
  }

  find(top, left, bottom, right) {
    const {blocks, counts, bits} = this;
    if (!blocks.size) return undefined;
    const first = top >>> bits;
    const last = bottom >>> bits;
    if (last - first >= blocks.size) {
      for (const list of blocks.values()) {
        const found = findIn(list, top, left, bottom, right);
        if (found) return found;
      }
      return undefined;
    }
    for (let row = first; row <= last; row++) {
      if (counts[WIDE]) {
        const found = this._findAt(row * PER_ROW + WIDE, top, left, bottom, right);
        if (found) return found;
      }
      for (let column = left >>> COLUMN_BITS; column <= right >>> COLUMN_BITS; column++) {
        const found = counts[column] && this._findAt(row * PER_ROW + column, top, left, bottom, right);
        if (found) return found;
      }
    }
    return undefined;
  }

  _findAt(place, top, left, bottom, right) {
    const list = this.blocks.get(place);
    return list && findIn(list, top, left, bottom, right);
  }
}

// A range is an object with top, left, bottom and right. These must not change while it is here
class RangeIndex {
  constructor() {
    // most sheets have no range
    this._levels = undefined;
    // the range as it was, so that `remove` finds it
    this._known = undefined;
    // the ones that have no place in the levels yet. When rows move, all the ranges go away and come back, and
    // often nobody looks for one before the next move. Only the first `_nWaiting` count: when each new range is looked
    // for, an array that gets empty and has one again would be made again each time
    this._waiting = [];
    this._nWaiting = 0;
  }

  get size() {
    return this._known ? this._known.size : 0;
  }

  _levelOf({top, bottom}) {
    const levels = this._levels;
    const rows = bottom - top;
    if (rows < 64 * 2 ** LEVELS[0]) return levels[0];
    return rows < 64 * 2 ** LEVELS[1] ? levels[1] : levels[2];
  }

  add(range) {
    const {top, left, bottom, right} = range;
    const entry = {top, left, bottom, right, range, isPlaced: false, isLifted: false};
    if (!this._known) {
      this._levels = LEVELS.map(bits => new Level(bits));
      this._known = new Map();
    }
    this._known.set(range, entry);
    this._waiting[this._nWaiting++] = entry;
    // the ones that went away while they waited
    if (this._nWaiting > 2 * this._known.size + 64) {
      this._waiting = this._waiting.slice(0, this._nWaiting).filter(one => this._known.get(one.range) === one);
      this._nWaiting = this._waiting.length;
    }
  }

  _placeAll() {
    const {_waiting: waiting, _nWaiting: count} = this;
    let n = 0;
    for (let i = 0; i < count; i++) {
      const entry = waiting[i];
      waiting[i] = undefined;
      // it may be gone, or here again as another one
      const isHere = this._known.get(entry.range) === entry;
      if (isHere && entry.isLifted) {
        // nobody can find it before it is there again
        waiting[n++] = entry;
      } else if (isHere) {
        entry.isPlaced = true;
        this._levelOf(entry).add(entry);
      }
    }
    this._nWaiting = n;
  }

  remove(range) {
    const entry = this._known && this._known.get(range);
    if (!entry) return;
    this._known.delete(range);
    if (entry.isPlaced) this._levelOf(entry).remove(entry);
    // nothing to look for, and what waits must not pile up
    if (!this._known.size) {
      this._waiting = [];
      this._nWaiting = 0;
    }
  }

  // A range that moves: `lift` before it changes, and `put` after that
  lift(range) {
    const entry = this._known && this._known.get(range);
    if (!entry) return;
    entry.isLifted = true;
    if (!entry.isPlaced) return;
    this._levelOf(entry).remove(entry);
    entry.isPlaced = false;
    this._waiting[this._nWaiting++] = entry;
  }

  put(range) {
    const entry = this._known && this._known.get(range);
    if (!entry) {
      this.add(range);
      return;
    }
    entry.isLifted = false;
    entry.top = range.top;
    entry.left = range.left;
    entry.bottom = range.bottom;
    entry.right = range.right;
  }

  // one of the ranges that have a cell in common with this one, or undefined
  find({top, left, bottom, right}) {
    return this._find(top, left, bottom, right);
  }

  // the same without an object
  has(top, left, bottom, right) {
    return this._find(top, left, bottom, right) !== undefined;
  }

  findAt(row, col) {
    return this._find(row, col, row, col);
  }

  _find(top, left, bottom, right) {
    if (!this.size) return undefined;
    if (this._nWaiting) this._placeAll();
    for (let i = 0; i < this._levels.length; i++) {
      const entry = this._levels[i].find(top, left, bottom, right);
      if (entry) return entry.range;
    }
    return undefined;
  }
}

module.exports = RangeIndex;
