const BaseXform = require('../base-xform');
const {parseBoolean} = require('../../../utils/utils');

class BooleanXform extends BaseXform {
  constructor(options) {
    super();

    this.tag = options.tag;
    this.attr = options.attr;
  }

  render(xmlStream, model) {
    if (model) {
      xmlStream.openNode(this.tag);
      xmlStream.closeNode();
    }
  }

  parseOpen(node) {
    if (node.name === this.tag) {
      // <b/> is the same as <b val="1"/>
      const value = node.attributes[this.attr];
      this.model = value === undefined || parseBoolean(value);
    }
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = BooleanXform;
