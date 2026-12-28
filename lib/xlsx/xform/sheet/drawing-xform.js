const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

class DrawingXform extends BaseXform {
  // `legacyDrawing` is the same, for the shapes of the notes
  constructor({tag = 'drawing'} = {}) {
    super();
    this.tag = tag;
  }

  render(xmlStream, model) {
    if (model) {
      xmlStream.leafNode(this.tag, {'r:id': model.rId});
    }
  }

  parseOpen(node) {
    switch (node.name) {
      case this.tag:
        this.model = {
          rId: utils.relId(node.attributes),
        };
        return true;
      default:
        return false;
    }
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = DrawingXform;
