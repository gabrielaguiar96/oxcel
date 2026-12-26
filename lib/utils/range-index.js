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

class Level {
  constructor(bits) {
    this.bits = bits;
    this.blocks = new Map(); // place => ranges
    this.counts = new Uint32Array(PER_ROW); // how many are in each column of blocks
  }

  // calls `use` for the places of a range until it gives true
  _some(range, use) {
    const {bits, counts} = this;
    const first = range.top >>> bits;
    const last = range.bottom >>> bits;
    for (let row = first; row <= last; row++) {
      if (range.isQuery || range.right - range.left >= 1024) {
        if ((!range.isQuery || counts[WIDE]) && use(row * PER_ROW + WIDE, WIDE)) return true;
        if (!range.isQuery) continue;
      }
      for (let column = range.left >>> COLUMN_BITS; column <= range.right >>> COLUMN_BITS; column++) {
        if ((!range.isQuery || counts[column]) && use(row * PER_ROW + column, column)) return true;
      }
    }
    return false;
  }

  add(range) {
    this._some(range, (place, column) => {
      const list = this.blocks.get(place);
      if (list) list.push(range);
      else this.blocks.set(place, [range]);
      this.counts[column]++;
    });
  }

  remove(range) {
    this._some(range, (place, column) => {
      const list = this.blocks.get(place);
      list.splice(list.indexOf(range), 1);
      if (!list.length) this.blocks.delete(place);
      this.counts[column]--;
    });
  }

  find(query) {
    const {top, left, bottom, right} = query;
    let found;
    const look = list => {
      found =
        list &&
        list.find(one => one.top <= bottom && one.bottom >= top && one.left <= right && one.right >= left);
      return !!found;
    };
    if (!this.blocks.size) return undefined;
    const rows = (bottom >>> this.bits) - (top >>> this.bits) + 1;
    if (rows > this.blocks.size) {
      for (const list of this.blocks.values()) if (look(list)) break;
    } else {
      this._some(query, place => look(this.blocks.get(place)));
    }
    return found;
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
    // often nobody looks for one before the next move
    this._waiting = [];
  }

  get size() {
    return this._known ? this._known.size : 0;
  }

  _levelOf({top, bottom}) {
    return this._levels.find(({bits}) => bottom - top < 64 * 2 ** bits) || this._levels[2];
  }

  add(range) {
    const {top, left, bottom, right} = range;
    const entry = {top, left, bottom, right, range, isPlaced: false, isLifted: false};
    if (!this._known) {
      this._levels = LEVELS.map(bits => new Level(bits));
      this._known = new Map();
    }
    this._known.set(range, entry);
    this._waiting.push(entry);
    // the ones that went away while they waited
    if (this._waiting.length > 2 * this._known.size + 64) {
      this._waiting = this._waiting.filter(one => this._known.get(one.range) === one);
    }
  }

  _placeAll() {
    const {_waiting: waiting} = this;
    this._waiting = [];
    waiting.forEach(entry => {
      // it may be gone, or here again as another one
      if (this._known.get(entry.range) !== entry) return;
      // nobody can find it before it is there again
      if (entry.isLifted) {
        this._waiting.push(entry);
        return;
      }
      entry.isPlaced = true;
      this._levelOf(entry).add(entry);
    });
  }

  remove(range) {
    const entry = this._known && this._known.get(range);
    if (!entry) return;
    this._known.delete(range);
    if (entry.isPlaced) this._levelOf(entry).remove(entry);
    // nothing to look for, and what waits must not pile up
    if (!this._known.size) this._waiting = [];
  }

  // A range that moves: `lift` before it changes, and `put` after that
  lift(range) {
    const entry = this._known && this._known.get(range);
    if (!entry) return;
    entry.isLifted = true;
    if (!entry.isPlaced) return;
    this._levelOf(entry).remove(entry);
    entry.isPlaced = false;
    this._waiting.push(entry);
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
    if (!this.size) return undefined;
    if (this._waiting.length) this._placeAll();
    const query = {top, left, bottom, right, isQuery: true};
    for (let i = 0; i < this._levels.length; i++) {
      const entry = this._levels[i].find(query);
      if (entry) return entry.range;
    }
    return undefined;
  }

  findAt(row, col) {
    return this.find({top: row, left: col, bottom: row, right: col});
  }
}

module.exports = RangeIndex;
