const BaseXform = require('../base-xform');
const {relIdOf} = require('../../../utils/utils');

// The model is the id of the rel
class ExternalReferenceXform extends BaseXform {
  render(xmlStream, model) {
    xmlStream.leafNode('externalReference', {'r:id': model});
  }

  parseOpen(node) {
    if (node.name === 'externalReference') {
      this.model = relIdOf(node);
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
