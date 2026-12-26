// A chart that came with a file. It is kept as it is (see ../xlsx/preserve-read.js), so this one only says
// what it is about, with the names of the sheets and the cells of now
const Anchor = require('./anchor');
const ChartReference = require('./chart-reference');
const {chartsOf, read} = require('../xlsx/keep/charts');
const {References} = require('../xlsx/keep/references');

const refuse = () => {
  throw new Error('Chart: this one came with the file, and it can only be read. addChart makes one that can change');
};

// what follows the formulas of a file, as when it is written
const followerOf = ({name, workbook}) => {
  const sheets = workbook.worksheets.map(({id, name: own, _preserved: kept, _moves: moves, _cellMoves: cellMoves}) => ({
    id,
    name: own,
    preserved: kept && {...kept, moves, cellMoves},
  }));
  const references = new References(sheets, workbook._preserved);
  return formula => references.formula(formula, references.sheetOf(name));
};

class FileChart {
  constructor(worksheet, {index, name, ext, part}) {
    // a chart in a console should not show all that the file has
    Object.defineProperties(this, {
      worksheet: {value: worksheet},
      _kept: {value: {index, name, ext, part}},
    });
  }

  static allOf(worksheet, drawing) {
    return chartsOf(drawing).map(chart => new FileChart(worksheet, chart));
  }

  get isFromFile() {
    return true;
  }

  // the part does not change, and most of the time nobody asks
  get _about() {
    if (!this._kept.about) this._kept.about = read(this._kept.part);
    return this._kept.about;
  }

  // As in the options of addChart: cells of the same sheet have no name before them. A name, or a list of
  // ranges, is no such option, and it is as in the file
  _follow() {
    const {worksheet} = this;
    const follow = followerOf(worksheet);
    const cells = formula => {
      const now = follow(formula);
      const reference = new ChartReference(now, {worksheet, workbook: worksheet.workbook});
      return reference.isWrong ? now : reference.text;
    };
    return value => (value && value.formula ? {formula: cells(value.formula)} : value && cells(value));
  }

  get name() {
    return this._kept.name;
  }

  get type() {
    return this._about.type;
  }

  get title() {
    const {title} = this._about;
    return typeof title === 'object' ? this._follow()(title) : title;
  }

  get series() {
    const follow = this._follow();
    return this._about.series.map(own => {
      const series = {...own};
      if (typeof own.name === 'object') series.name = follow(own.name);
      ['categories', 'values', 'sizes'].forEach(name => {
        if (own[name]) series[name] = follow(own[name]);
      });
      return series;
    });
  }

  // undefined for one that is not at a cell
  get range() {
    const {worksheet, _kept: {index, ext}} = this;
    const place = worksheet._placesOfShapes()[index];
    if (!place) return undefined;
    const corner = own => Object.freeze(new Anchor(worksheet, own));
    const {tl, br, editAs} = place;
    const range = {tl: corner(tl), editAs};
    if (br) range.br = corner(br);
    if (ext) range.ext = Object.freeze({...ext});
    return Object.freeze(range);
  }

  get options() {
    return undefined;
  }
}

['name', 'type', 'title', 'series', 'range', 'options'].forEach(name => {
  const {get} = Object.getOwnPropertyDescriptor(FileChart.prototype, name);
  Object.defineProperty(FileChart.prototype, name, {get, set: refuse, configurable: true});
});
FileChart.refuse = refuse;

module.exports = FileChart;
