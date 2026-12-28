// The cells of a workbook with `ownStyles`. Few have it, and Bun took 5% longer to write some sheets only because Cell
// was the base of another class, so nobody loads this without the option
const Cell = require('./cell');

const {NAMED, STYLE_KEYS, SharedStyle, isFileStyle, keepName} = Cell;

// what is in a style, without the time that JSON takes
const copyDeep = value => {
  if (typeof value !== 'object' || value === null) return value;
  if (Array.isArray(value)) return value.map(copyDeep);
  const copy = {...value};
  // eslint-disable-next-line no-restricted-syntax, guard-for-in
  for (const key in copy) copy[key] = copyDeep(copy[key]);
  return copy;
};

// The same as `Cell.cloneStyle`. Here a change may be inside a part (`cell.font.bold = true`), so the name knows how
// the parts were in the file
const ownStyle = style => {
  const own = keepName(copyDeep(style), style);
  if (own[NAMED]) own[NAMED].before = style[NAMED].before || style[NAMED].parts;
  return own;
};

// It gets a copy of the style of the file when somebody asks for it
class OwnCell extends Cell {
  get style() {
    if (this._style instanceof SharedStyle || isFileStyle(this._style)) this._style = ownStyle(this._style);
    return this._style;
  }

  set style(value) {
    this._style = value;
  }
}
STYLE_KEYS.forEach(key => {
  const {get} = Object.getOwnPropertyDescriptor(Cell.prototype, key) || {};
  if (!get) return;
  Object.defineProperty(OwnCell.prototype, key, {
    configurable: true,
    // a text needs no copy
    get: key === 'numFmt' ? get : function() { return this.style[key]; },
    set(value) { this.style[key] = value; },
  });
});

module.exports = {OwnCell, ownStyle};
