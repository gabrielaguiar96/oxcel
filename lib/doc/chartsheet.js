'use strict';

// A sheet that is only a chart, of `addChartsheet`. Those that came with a file are kept as they are, see
// ../xlsx/preserve-read.js
const Chart = require('./chart');
const {checkName} = require('./sheet-name');
const {chartsheetOptions} = require('./chart-options');

class Chartsheet {
  // `after` are the ids of the worksheets before it
  constructor(workbook, {name, chart, options = {}, after}) {
    const {state = 'visible', properties = {}} = chartsheetOptions(options, 'options');
    this.workbook = workbook;
    this.name = name;
    this._state = state;
    this.properties = properties;
    this.after = after;
    this.chart = Chart.ofWorkbook(workbook, chart);
  }

  get name() {
    return this._name;
  }

  set name(value) {
    const name = checkName(value);
    this.workbook._checkFreeName(name, this);
    this._name = name;
  }

  get state() {
    return this._state;
  }

  set state(state) {
    ({state: this._state} = chartsheetOptions({state}, 'options'));
  }

  // `properties` is an object that anybody can change, so it is looked at again
  get model() {
    const {name, state, properties, after, chart} = this;
    const options = chartsheetOptions({state, properties}, 'options');
    return {name, options, after: [...after], chart: chart.options};
  }
}

module.exports = Chartsheet;
