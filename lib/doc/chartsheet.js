'use strict';

// A sheet that is only a chart, of `addChartsheet`. Those that came with a file are kept as they are, see
// ../xlsx/preserve-read.js
const Chart = require('./chart');
const {checkName} = require('./sheet-name');

const STATES = ['visible', 'hidden', 'veryHidden'];

class Chartsheet {
  // `after` are the ids of the worksheets before it
  constructor(workbook, {name, chart, state = 'visible', properties, after}) {
    if (!STATES.includes(state)) {
      throw new Error(`The state of a chart sheet must be one of ${STATES.map(own => `'${own}'`).join(', ')}`);
    }
    this.workbook = workbook;
    this.name = name;
    this.state = state;
    this.properties = {...properties};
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

  get model() {
    const {name, state, properties, after, chart} = this;
    return {name, state, properties: {...properties}, after: [...after], chart: chart.options};
  }
}

module.exports = Chartsheet;
