const BaseXform = require('./base-xform');

// Passes over an element that ExcelJS does not know, with all that is in it
class UnknownXform extends BaseXform {
  constructor() {
    super();
    this.depth = 0;
  }

  parseOpen() {
    this.depth++;
    return true;
  }

  parseClose() {
    this.depth--;
    return this.depth > 0;
  }
}

module.exports = UnknownXform;
