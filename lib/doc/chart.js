// A chart that somebody makes with `addChart`. The ones that came with a file are kept as they are, see
// ./file-chart.js
const colCache = require('../utils/col-cache');
const Image = require('./image');
const ChartReference = require('./chart-reference');
const {normalize, mapReferences, fail} = require('./chart-options');

const EDIT_AS = ['oneCell', 'twoCell', 'absolute'];
// as Excel makes them
const SIZE = {width: 480, height: 288};

const isNumber = value => typeof value === 'number' && Number.isFinite(value);

// a chart needs a place, and a picture without one makes a file that Excel repairs
const checkRange = range => {
  if (typeof range === 'string') {
    if (/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(:\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$/i.test(range)) return;
    fail('range', `must be like 'E2:L18' or 'E2', not '${range}'`);
  }
  const {tl, br, ext, editAs} = range || {};
  const isCorner = place =>
    !!place &&
    ((isNumber(place.col) && isNumber(place.row) && place.col >= 0 && place.row >= 0) ||
      (isNumber(place.nativeCol) && isNumber(place.nativeRow) && place.nativeCol >= 0 && place.nativeRow >= 0));
  if (!isCorner(tl)) fail('range.tl', 'must be a place like {col: 4, row: 1}');
  if (br !== undefined && !isCorner(br)) fail('range.br', 'must be a place like {col: 11, row: 17}');
  if (!br && ext !== undefined && !(ext && ext.width > 0 && ext.height > 0)) {
    fail('range.ext', 'must be a size like {width: 480, height: 288}');
  }
  if (editAs !== undefined && !EDIT_AS.includes(editAs)) {
    fail('range.editAs', `must be one of ${EDIT_AS.map(name => `'${name}'`).join(', ')}`);
  }
};

const toRange = range => {
  if (typeof range === 'string') {
    const text = range.replace(/\$/g, '').toUpperCase();
    if (text.includes(':')) return text;
    const {col, row} = colCache.decodeAddress(text);
    return {tl: {col: col - 1, row: row - 1}, ext: SIZE};
  }
  return range.br || range.ext ? range : {...range, ext: SIZE};
};

// the charts of all the sheets
const allOf = workbook => [
  ...ChartReference.sheetsOf(workbook).flatMap(({_charts: charts}) => charts),
  ...(workbook._chartsheets || []).map(({chart}) => chart),
];

class Chart {
  constructor(worksheet, options, range) {
    this.worksheet = worksheet;
    this.workbook = worksheet.workbook;
    this.options = options;
    if (range === undefined) fail('range', 'is missing. It says where the chart is, like \'E2:L18\'');
    checkRange(range);
    // the place of a chart is that of a picture
    ({range: this.range} = new Image(worksheet, {type: 'image', range: toRange(range)}));
    const {tl, br} = this.range;
    if (br && !(br.col > tl.col && br.row > tl.row)) fail('range', 'has no width or no height');
  }

  // one that is a sheet of its own, and has no place
  static ofWorkbook(workbook, options) {
    const chart = Object.create(Chart.prototype);
    chart.workbook = workbook;
    chart.options = options;
    return chart;
  }

  get isFromFile() {
    return false;
  }

  get type() {
    return this._options.type;
  }

  get name() {
    return this._options.name;
  }

  // A copy. To change something, give the new options, and they are checked again
  get options() {
    return mapReferences(this._options, reference => reference.text);
  }

  set options(value) {
    const {worksheet, workbook} = this;
    this._options = normalize(value, {worksheet, workbook});
    this.settle();
    // a streaming writer takes the values while the rows go by
    if (worksheet && worksheet._watchChart) worksheet._watchChart(this);
  }

  eachReference(callback) {
    mapReferences(this._options, callback);
  }

  settle() {
    this.eachReference(reference => reference.settle());
  }

  get model() {
    const {tl, br, ext, editAs} = this.range;
    return {
      options: this.options,
      range: {tl: tl.model, br: br && br.model, ext: ext && {...ext}, editAs},
    };
  }

  static fromModel(worksheet, {options, range}) {
    return new Chart(worksheet, options, range);
  }

  // The rows or columns of `worksheet` came or went: the charts of all the sheets follow its cells
  static spliceAll(worksheet, change) {
    allOf(worksheet.workbook).forEach(chart =>
      chart.eachReference(reference => {
        reference.settle();
        if (reference.sheet === worksheet) reference.splice(change);
      })
    );
  }

  // Before a sheet gets another name or goes away: the charts must know which one they are about
  static settleAll(workbook) {
    allOf(workbook).forEach(chart => chart.settle());
  }
}

module.exports = Chart;
