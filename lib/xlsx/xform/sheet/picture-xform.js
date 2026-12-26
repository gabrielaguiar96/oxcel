const BaseXform = require('../base-xform');
const {relIdOf} = require('../../../utils/utils');

class PictureXform extends BaseXform {
  get tag() {
    return 'picture';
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
          rId: relIdOf(node),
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

module.exports = PictureXform;
