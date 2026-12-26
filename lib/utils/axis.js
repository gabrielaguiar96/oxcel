'use strict';

// All the columns or all the rows, one after the other
class Axis {
  // `special` has [index, size] of those that do not have the default size, in order
  constructor(size, count, special) {
    this.size = size;
    this.count = count;
    this.special = special;
    // how much the first ones of `special` add to where the next one starts
    let sum = 0;
    this.sums = special.map(([, own]) => (sum += own - size));
  }

  // how many of `special` are before the first one for which `isPast` is true
  _search(isPast) {
    let from = 0;
    let to = this.special.length;
    while (from < to) {
      const middle = Math.floor((from + to) / 2);
      if (isPast(middle)) to = middle;
      else from = middle + 1;
    }
    return from;
  }

  _before(n) {
    return n ? this.sums[n - 1] : 0;
  }

  sizeAt(index) {
    const n = this._search(i => this.special[i][0] >= index);
    return n < this.special.length && this.special[n][0] === index ? this.special[n][1] : this.size;
  }

  startOf(index) {
    return (index * this.size) + this._before(this._search(i => this.special[i][0] >= index));
  }

  // from the start of the first one to a place in one of them
  positionOf(index, offset) {
    return this.startOf(index) + Math.min(Math.max(offset, 0), this.sizeAt(index));
  }

  // which one is at a position, and how far it is from its start
  at(position) {
    const n = this._search(i => {
      const [index, own] = this.special[i];
      return (index * this.size) + this._before(i) + own > position;
    });
    let start = this._before(n);
    let index;
    if (n < this.special.length && (this.special[n][0] * this.size) + start <= position) {
      [index] = this.special[n];
    } else if (this.size) {
      index = Math.floor((position - start) / this.size);
    } else {
      index = this.count;
    }
    if (index >= this.count) {
      // after the last one there is nothing
      index = this.count - 1;
      return {index, offset: this.sizeAt(index)};
    }
    start = this.startOf(index);
    return {index, offset: Math.floor(position - start)};
  }
}

module.exports = Axis;
