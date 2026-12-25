class SharedStrings {
  constructor() {
    this._values = [];
    this._totalRefs = 0;
    this._hash = new Map(); // by the text of the value
  }

  get count() {
    return this._values.length;
  }

  get values() {
    return this._values;
  }

  get totalRefs() {
    return this._totalRefs;
  }

  getString(index) {
    return this._values[index];
  }

  add(value) {
    const text = typeof value === 'string' ? value : String(value);
    let index = this._hash.get(text);
    if (index === undefined) {
      index = this._values.length;
      this._hash.set(text, index);
      this._values.push(value);
    }
    this._totalRefs++;
    return index;
  }

  // the names of these in StringTable
  addText(text) {
    return this.add(text);
  }

  specialDone() {}
}

module.exports = SharedStrings;
