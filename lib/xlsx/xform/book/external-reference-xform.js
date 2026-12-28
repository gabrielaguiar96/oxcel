const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

// The model is the id of the rel
class ExternalReferenceXform extends BaseXform {
  render(xmlStream, model) {
    xmlStream.leafNode('externalReference', {'r:id': model});
  }

  parseOpen(node) {
    if (node.name === 'externalReference') {
      this.model = utils.relId(node.attributes);
      return true;
    }
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = ExternalReferenceXform;
