class SharedStrings {
  constructor() {
    this._values = [];
    this._totalRefs = 0;
    this._hash = new Map(); // by the text of the value
    this._richHash = new Map(); // of rich texts, by their JSON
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
    if (typeof value === 'string') return this.addText(value);
    if (value && value.richText) return this._addRichText(value);
    const text = String(value);
    this._totalRefs++;
    const index = this._hash.get(text);
    return index === undefined ? this._addNew(text, value) : index;
  }

  // only for a string
  addText(text) {
    this._totalRefs++;
    const index = this._hash.get(text);
    return index === undefined ? this._addNew(text, text) : index;
  }

  // one cell less has a string
  forget() {
    this._totalRefs--;
  }

  _addNew(text, value) {
    const index = this._values.length;
    this._hash.set(text, index);
    this._values.push(value);
    return index;
  }

  _addRichText({richText}) {
    const json = JSON.stringify(richText);
    let index = this._richHash.get(json);
    if (index === undefined) {
      index = this._values.length;
      this._richHash.set(json, index);
      // a copy: the user may change the object for the next cell
      this._values.push({richText: JSON.parse(json)});
    }
    this._totalRefs++;
    return index;
  }

  // StringTable has this one too
  specialDone() {}
}

module.exports = SharedStrings;
