/* eslint-disable max-classes-per-file */
const colCache = require('../utils/col-cache');
const _ = require('../utils/under-dash');
const Enums = require('./enums');
const lazy = require('../utils/lazy')({
  Values: () => require('./cell-values'),
  Note: () => require('./note'),
  DefaultFont: () => require('./default-font'),
  utils: () => require('../utils/utils'),
});
// Cell requirements
//  Operate inside a worksheet
//  Store and retrieve a value with a range of types: text, number, date, hyperlink, reference, formula, etc.
//  Manage/use and manipulate cell format either as local to cell or inherited from column or row.

const STYLE_KEYS = ['numFmt', 'font', 'alignment', 'border', 'fill', 'protection', 'quotePrefix', 'complement'];

// A style that belongs to no cell in particular. Cells use it until somebody asks for their
// style. Then they get a copy of their own. Every other style object is one that the user can
// have, and it is never copied: ExcelJS shares it between cells, so changes show in all of them.
class SharedStyle {}

const EMPTY_STYLE = Object.freeze(new SharedStyle());

// A style of a file, which all the cells, rows and columns that have it share. The user can have it,
// as in ExcelJS. But who sets a font or a fill gets a new style, so that the others stay as they were
const fileStyles = new WeakSet();
// to ask for it takes time, and most workbooks do not come from a file
let hasFileStyles = false;
const isFileStyle = style => hasFileStyles && fileStyles.has(style);
const markFileStyle = style => {
  fileStyles.add(style);
  hasFileStyles = true;
  return style;
};

// The style of a file with this property has a name, like `Percent` in Excel. A copy of the style
// keeps it. See ../xlsx/xform/style/styles-xform.js
const NAMED = Symbol('named');

// What a file says of the result of a formula like =IF(A1="","",A1): it is a text without characters.
// For the user there is no result, as in ExcelJS, but the file that we write says it again. It is the
// `result` of a PlainFormula, and in the model of a cell it is a property that is true
const EMPTY_TEXT = Symbol('empty text');

const isEmptyStyle = s =>
  !s || !(s.numFmt || s.font || s.alignment || s.border || s.fill || s.protection || s.quotePrefix || s.pivotButton || s.complement || s[NAMED]);

// `copy` has copies of the parts of `style`. The ones that are still as in the file stay so
const keepName = (copy, style) => {
  const named = style[NAMED];
  if (named) {
    const parts = {...named.parts};
    STYLE_KEYS.forEach(key => {
      if (style[key] === parts[key]) parts[key] = copy[key];
    });
    copy[NAMED] = {...named, parts};
  }
  return copy;
};

// a copy of a style with all that is in it
const cloneStyle = style => keepName(JSON.parse(JSON.stringify(style)), style);

// true if this part of a style with a name is still the one of the file
const isStillNamed = (style, key) => {
  const {parts, before} = style[NAMED];
  return style[key] === parts[key] && (!before || _.isEqual(style[key], before[key]));
};

// true if `merged` is still what merging nothing over `style` would give
const isStyleSnapshot = (merged, style) => {
  for (let i = 0; i < STYLE_KEYS.length; i++) {
    const key = STYLE_KEYS[i];
    if (merged[key] !== (style[key] || undefined)) return false;
  }
  return merged[NAMED] === style[NAMED];
};

const mergeStyle = (rowStyle, colStyle, style) => {
  for (let i = 0; i < STYLE_KEYS.length; i++) {
    const key = STYLE_KEYS[i];
    const value = (rowStyle && rowStyle[key]) || (colStyle && colStyle[key]);
    if (value) style[key] = value;
  }
  const named = (rowStyle && rowStyle[NAMED]) || (colStyle && colStyle[NAMED]);
  if (named) style[NAMED] = named;
  return style;
};

// `owner` is the row or column whose style is not empty. The merged object is cached there, so
// that many cells share one object
const snapshotStyle = (owner, style) => {
  let snapshot = owner._cellStyle;
  if (!snapshot || !isStyleSnapshot(snapshot, style)) {
    snapshot = owner._cellStyle = mergeStyle(null, style, new SharedStyle());
  }
  return snapshot;
};

// Many cells get the same styles one after the other. This remembers for each property the last
// steps from one shared style to the next, so that these cells share the last one too
const STEPS = 32;
const steps = {};
STYLE_KEYS.forEach(key => {
  steps[key] = {
    from: new Array(STEPS).fill(undefined),
    values: new Array(STEPS).fill(undefined),
    to: new Array(STEPS).fill(undefined),
    // true if `from` is a style of a file. To ask for it takes long for a step that so many cells do
    files: new Array(STEPS).fill(false),
    next: 0,
  };
});

const isStep = (style, name, to) => STYLE_KEYS.every(key => key === name || style[key] === to[key]);

// The shared style that is `style` with one property changed. Without `always` it is undefined for
// a step that is new: a program that makes a new font for each cell has no use for shared styles
const changeShared = (style, name, value, always) => {
  const {from, values, to, files, next} = steps[name];
  let i = 0;
  while (i < STEPS && (from[i] !== style || values[i] !== value)) i++;
  const isNew = i === STEPS;
  // the user can change the style of a file after the step was made
  if (!isNew && files[i] && to[i] && !isStep(style, name, to[i])) to[i] = undefined;
  if (isNew) {
    i = next;
    steps[name].next = (next + 1) % STEPS;
    from[i] = style;
    values[i] = value;
    to[i] = undefined;
    files[i] = isFileStyle(style);
  }
  if (to[i] === undefined && (always || !isNew)) {
    to[i] = Object.assign(new SharedStyle(), style, {[name]: value});
  }
  return to[i];
};

const setStyle = (cell, name, value) => {
  if (cell._style instanceof SharedStyle || isFileStyle(cell._style)) {
    const style = changeShared(cell._style, name, value, false);
    if (style) {
      cell._style = style;
      return;
    }
    const own = {...cell._style};
    own[name] = value;
    cell._style = own;
    return;
  }
  cell.style[name] = value;
};

// 0, false and '' are results too
const hasResult = result =>
  result !== undefined && result !== null && result !== EMPTY_TEXT && !Number.isNaN(result);

// A formula that is not shared and not an array formula. It never changes, so it can be a plain
// value too
class PlainFormula {
  constructor(formula, result) {
    this.formula = formula;
    this.result = result;
  }

  // what the user gets
  get value() {
    return hasResult(this.result)
      ? {formula: this.formula, result: this.result}
      : {formula: this.formula};
  }
}

// One that has moved with its cells. Its text is made when somebody asks for it, for it may move again
class MovedFormula extends PlainFormula {
  constructor(parsed, result) {
    super(undefined, result);
    this.parsed = parsed;
  }

  get formula() {
    if (this.text === undefined) this.text = this.parsed.text;
    return this.text;
  }

  // the constructor of the other class sets it
  set formula(value) {
    this.text = value;
  }
}

// A plain value is one that a row can keep without a Cell: null, a string, a number, a boolean, a
// Date or a PlainFormula. This gives the plain value for a value from the user, or undefined.
const toPlain = v => {
  switch (typeof v) {
    case 'string':
    case 'number':
    case 'boolean':
      return v;
    case 'object':
      if (v === null || v instanceof Date) return v;
      if (
        typeof v.formula === 'string' &&
        v.formula &&
        !v.shareType &&
        !v.ref &&
        !v.sharedFormula &&
        !v.hyperlink
      ) {
        return new PlainFormula(v.formula, v.result);
      }
      // a date of another context, like the ones in the tests of Jest
      if (typeof v.getTime === 'function' && Object.prototype.toString.call(v) === '[object Date]') return new Date(v.getTime());
      return undefined;
    default:
      return undefined;
  }
};

// the opposite
const fromPlain = v => (v instanceof PlainFormula ? v.value : v);

const plainType = v => {
  switch (typeof v) {
    case 'string':
      return Enums.ValueType.String;
    case 'number':
      return Enums.ValueType.Number;
    case 'boolean':
      return Enums.ValueType.Boolean;
    default:
      if (v === null) return Enums.ValueType.Null;
      return v instanceof Date ? Enums.ValueType.Date : Enums.ValueType.Formula;
  }
};

// if a model says no more than a plain value in the cell of this address does
const isPlainModel = (model, address) => {
  const {type, value} = model;
  if (model.address !== address) return false;
  if (type !== plainType(value) || type === Enums.ValueType.Formula || typeof value === 'undefined') return false;
  const keys = Object.keys(model);
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i];
    if (key !== 'address' && key !== 'type' && key !== 'value' && key !== 'style' && key !== 'comment') return false;
  }
  return true;
};

// A cell holds its value in one of two ways:
//  - `_val` undefined: `_raw` is a plain value (see toPlain)
//  - otherwise `_val` is one of the Value classes of cell-values.js
// `_style` may be a SharedStyle.
class Cell {
  // `style` is internal: the style of a cell that a row kept as a plain value
  constructor(row, column, address, raw, style) {
    if (!row || !column) {
      throw new Error('A Cell needs a Row');
    }

    this._row = row;
    this._column = column;
    this._val = undefined;
    if (style !== undefined) {
      this._raw = raw;
      this._style = style;
    } else {
      colCache.validateAddress(address);
      this._raw = null;
      this._style = Cell.sharedStyle(row, column);
      this._address = address;
    }
  }

  get _value() {
    if (this._val === undefined) {
      this._val = lazy.Values.Value.create(plainType(this._raw), this, this._raw);
      this._raw = null;
      this._markSpecial();
    }
    return this._val;
  }

  set _value(value) {
    this._val = value;
    this._raw = null;
    this._markSpecial();
  }

  // Who writes a file wants to know how many cells are not plain. Most sheets have none, and then
  // nobody has to look at each cell
  _markSpecial() {
    const {worksheet} = this._row;
    if (worksheet) worksheet._hasSpecial = true;
  }

  _setComment(note) {
    this._comment = note;
    this._markSpecial();
  }

  // to another place in the sheet
  _moveTo(row, column) {
    this._row = row;
    this._column = column;
    this._address = undefined;
    if (this._val !== undefined) this._val.address = this.address;
  }

  get style() {
    if (this._style instanceof SharedStyle) {
      this._style = Object.assign({}, this._style);
    }
    return this._style;
  }

  set style(value) {
    this._style = value;
  }

  get worksheet() {
    return this._row.worksheet;
  }

  get workbook() {
    return this._row.worksheet.workbook;
  }

  // help GC by removing cyclic (and other) references
  destroy() {
    delete this._style;
    delete this._val;
    delete this._raw;
    delete this._row;
    delete this._column;
    delete this._address;
  }

  // =========================================================================
  // Styles stuff
  get numFmt() {
    return this._style.numFmt;
  }

  set numFmt(value) {
    setStyle(this, 'numFmt', value);
  }

  get font() {
    return this._style.font;
  }

  set font(value) {
    setStyle(this, 'font', value);
  }

  // The font that Excel shows: the one of the cell, or else the one of the workbook. It is a copy,
  // so a change in it changes no cell
  get effectiveFont() {
    const {workbook, font} = this;
    // a reader that skips the styles does not know it
    if (!font && workbook._hasStyles === false) return {};
    const {defaultFont, _fileStyles: file} = workbook;
    // the one of a file is as the file has it
    const isOfFile = defaultFont && (workbook._hasStyles || (file && file.font === defaultFont));
    const shown = {...(font || (isOfFile ? defaultFont : lazy.DefaultFont.defaultFontOf(defaultFont)))};
    if (shown.color) shown.color = {...shown.color};
    return shown;
  }

  get alignment() {
    return this._style.alignment;
  }

  set alignment(value) {
    setStyle(this, 'alignment', value);
  }

  get border() {
    return this._style.border;
  }

  set border(value) {
    setStyle(this, 'border', value);
  }

  get fill() {
    return this._style.fill;
  }

  set fill(value) {
    setStyle(this, 'fill', value);
  }

  get quotePrefix() {
    return this._style.quotePrefix;
  }

  set quotePrefix(value) {
    setStyle(this, 'quotePrefix', value);
  }

  get protection() {
    return this._style.protection;
  }

  set protection(value) {
    setStyle(this, 'protection', value);
  }

  _mergeStyle(rowStyle, colStyle, style) {
    return mergeStyle(rowStyle, colStyle, style);
  }

  // =========================================================================
  // return the address for this cell
  get address() {
    if (this._address === undefined) {
      this._address = this._column.letter + this._row.number;
    }
    return this._address;
  }

  get row() {
    return this._row.number;
  }

  get col() {
    return this._column.number;
  }

  get $col$row() {
    return `$${this._column.letter}$${this.row}`;
  }

  // =========================================================================
  // Value stuff

  get type() {
    return this._val === undefined ? plainType(this._raw) : this._val.type;
  }

  get effectiveType() {
    if (this._val === undefined && !(this._raw instanceof PlainFormula)) {
      return plainType(this._raw);
    }
    return this._value.effectiveType;
  }

  // The number in the file as a time in milliseconds: for a duration or a time of the day, for which a
  // Date is of little use
  get duration() {
    const {value} = this;
    const time = value && value.result !== undefined ? value.result : value;
    let days = time;
    if (time instanceof Date) {
      // the reader of a stream has them in a model
      const {properties} = this.workbook;
      const {date1904} = (properties && properties.model) || properties || {};
      days = lazy.utils.toNumber(time, date1904, this.numFmt || lazy.utils.DATE_FORMAT);
    }
    return Number.isFinite(days) ? Math.round(days * 24 * 3600 * 1000) : undefined;
  }

  toCsvString() {
    return this._value.toCsvString();
  }

  // =========================================================================
  // Merge stuff

  addMergeRef() {
    this._mergeCount++;
  }

  releaseMergeRef() {
    this._mergeCount--;
  }

  get isMerged() {
    return this._mergeCount > 0 || this.type === Cell.Types.Merge;
  }

  // the cell of a merge that has the value: the first one
  get isMergeMaster() {
    return this._mergeCount > 0;
  }

  // any other cell of a merge
  get isMergeChild() {
    return this.type === Cell.Types.Merge;
  }

  // `covered` is what `_covered` gave
  merge(master, ignoreStyle, covered) {
    this._value.release();
    this._value = lazy.Values.Value.create(Cell.Types.Merge, this, master);
    if (covered) this._val.model.covered = covered;
    if (!ignoreStyle) {
      this.style = master.style;
    }
  }

  // The value of its own, as a model. A file can have one in a cell that is not the first of a merge:
  // nobody sees it, but Excel shows it again when the merge goes away
  _covered() {
    const {type} = this;
    if (type === Cell.Types.Null || type === Cell.Types.Merge) return undefined;
    const {address, style, comment, shareType, ref, sharedFormula, formula, isDynamic, dataTable, ...covered} =
      this._value.model;
    if (formula || sharedFormula) {
      covered.formula = this._value.type === Cell.Types.Formula ? this.formula : lazy.Values.formulaOf(this);
      if (shareType === 'array') Object.assign(covered, {shareType, ref, ...(isDynamic && {isDynamic})});
    }
    return dataTable ? undefined : covered;
  }

  _setNull() {
    this._val = undefined;
    this._raw = null;
  }

  unmerge() {
    if (this.type === Cell.Types.Merge) {
      this._value.release();
      this._value = lazy.Values.Value.create(Cell.Types.Null, this);
      this.style = this._mergeStyle(this._row.style, this._column.style, {});
    }
  }

  isMergedTo(master) {
    if (this.type !== Cell.Types.Merge) return false;
    return this._value.isMergedTo(master);
  }

  get master() {
    if (this.type === Cell.Types.Merge) {
      return this._value.master;
    }
    return this; // an unmerged cell is its own master
  }

  get isHyperlink() {
    return this.type === Cell.Types.Hyperlink;
  }

  get hyperlink() {
    return this._value.hyperlink;
  }

  // return the value
  get value() {
    return this._val === undefined ? fromPlain(this._raw) : this._val.value;
  }

  // set the value - can be number, string or raw
  set value(v) {
    if (this._val !== undefined) {
      // special case - merge cells set their master's value
      if (this._val.type === Cell.Types.Merge) {
        this._val.master.value = v;
        return;
      }
      this._val.release(v);
    }

    // assign value
    const plain = v === undefined ? null : toPlain(v);
    if (plain !== undefined) {
      this._val = undefined;
      this._raw = plain;
    } else {
      this._value = lazy.Values.Value.create(lazy.Values.Value.getType(v), this, v);
      this._knowShared();
    }
  }

  _knowShared() {
    const {model} = this._val;
    if (model && (model.sharedFormula || model.ref)) this.worksheet._hasSharedFormulas = true;
  }

  get note() {
    return this._comment && this._comment.note;
  }

  set note(note) {
    this._setComment(new lazy.Note(note));
  }

  get text() {
    if (this._val === undefined && !(this._raw instanceof PlainFormula)) {
      return this._raw === null ? '' : this._raw.toString();
    }
    return this._value.toString();
  }

  get html() {
    return _.escapeHtml(this.text);
  }

  toString() {
    return this.text;
  }

  _upgradeToHyperlink(hyperlink) {
    // if this cell is a string, turn it into a Hyperlink
    if (this.type === Cell.Types.String) {
      this._value = lazy.Values.Value.create(Cell.Types.Hyperlink, this, {
        text: this._value.value,
        hyperlink,
      });
    }
  }

  // =========================================================================
  // Formula stuff
  get formula() {
    return this._value.formula;
  }

  get result() {
    return this._value.result;
  }

  get formulaType() {
    return this._value.formulaType;
  }

  // =========================================================================
  // Name stuff
  get fullAddress() {
    const {worksheet} = this._row;
    return {
      sheetName: worksheet.name,
      address: this.address,
      row: this.row,
      col: this.col,
    };
  }

  get name() {
    return this.names[0];
  }

  set name(value) {
    this.names = [value];
  }

  get names() {
    return this.workbook.definedNames.getNamesEx(this.fullAddress);
  }

  set names(value) {
    const {definedNames} = this.workbook;
    definedNames.removeAllNames(this.fullAddress);
    value.forEach(name => {
      definedNames.addEx(this.fullAddress, name, this.worksheet.id);
    });
  }

  addName(name) {
    this.workbook.definedNames.addEx(this.fullAddress, name, this.worksheet.id);
  }

  removeName(name) {
    this.workbook.definedNames.removeEx(this.fullAddress, name);
  }

  removeAllNames() {
    this.workbook.definedNames.removeAllNames(this.fullAddress);
  }

  // =========================================================================
  // Data Validation stuff
  get _dataValidations() {
    return this.worksheet.dataValidations;
  }

  get dataValidation() {
    return this._dataValidations.find(this.address);
  }

  set dataValidation(value) {
    this._dataValidations.add(this.address, value);
  }

  // =========================================================================
  // Model stuff

  get model() {
    const {model} = this._value;
    model.style = this.style;
    if (this._comment) {
      model.comment = this._comment.model;
    }
    return model;
  }

  set model(value) {
    if (this._val !== undefined) this._val.release(value);
    if (isPlainModel(value, this._address)) {
      this._val = undefined;
      this._raw = value.value;
    } else {
      // the model can be that of a cell in another sheet, and this cell changes its own when it moves
      const model = {...value};
      if (value.type === Cell.Types.Formula) {
        // no other type has many cells in a file that come here
        this._value = lazy.Values.Value.create(value.type, this, undefined, model);
      } else {
        this._value = lazy.Values.Value.create(value.type, this);
        this._value.model = model;
      }
      this._knowShared();
    }

    if (value.comment) {
      switch (value.comment.type) {
        case 'note':
          this._setComment(lazy.Note.fromModel(value.comment));
          break;
      }
    }

    if (value.style) {
      this.style = value.style;
    } else {
      this.style = {};
    }
  }
}
// Few cells have these of their own, and there can be millions of cells
Cell.prototype._address = undefined;
Cell.prototype._comment = undefined;
Cell.prototype._mergeCount = 0;

Cell.Types = Enums.ValueType;

// used by Row and by the xlsx engine
Cell.toPlain = toPlain;
Cell.fromPlain = fromPlain;
Cell.PlainFormula = PlainFormula;
Cell.MovedFormula = MovedFormula;
Cell.plainType = plainType;
Cell.SharedStyle = SharedStyle;
Cell.isFileStyle = isFileStyle;
Cell.markFileStyle = markFileStyle;
Cell.NAMED = NAMED;
Cell.EMPTY_TEXT = EMPTY_TEXT;
Cell.hasResult = hasResult;
Cell.cloneStyle = cloneStyle;
Cell.isStillNamed = isStillNamed;
Cell.STYLE_KEYS = STYLE_KEYS;
Cell.keepName = keepName;
Cell.changeShared = changeShared;
Cell.EMPTY_STYLE = EMPTY_STYLE;
Cell.isEmptyStyle = isEmptyStyle;

// the style of a new cell in this row and column, as an object that must not be changed
Cell.sharedStyle = (row, column) => {
  // `_style`, because `style` makes one. Something else than a Row, as in the tests of ExcelJS, has only `style`
  const rowStyle = row._style === undefined && row._slots === undefined ? row.style : row._style;
  const colStyle = column.style;
  if (isEmptyStyle(rowStyle)) {
    return isEmptyStyle(colStyle) ? EMPTY_STYLE : snapshotStyle(column, colStyle);
  }
  return isEmptyStyle(colStyle)
    ? snapshotStyle(row, rowStyle)
    : mergeStyle(rowStyle, colStyle, new SharedStyle());
};

module.exports = Cell;
