'use strict';

const lazy = require('../utils/lazy')({
  XLSX: () => require('../xlsx/xlsx'),
});

class ModelContainer {
  constructor(model) {
    this.model = model;
  }

  get xlsx() {
    if (!this._xlsx) {
      this._xlsx = new lazy.XLSX(this);
    }
    return this._xlsx;
  }
}

module.exports = ModelContainer;
