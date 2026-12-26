const BaseXform = require('../base-xform');
const {relIdOf} = require('../../../utils/utils');

class WorkbookPivotCacheXform extends BaseXform {
  render(xmlStream, model) {
    xmlStream.leafNode('pivotCache', {
      cacheId: model.cacheId,
      'r:id': model.rId,
    });
  }

  parseOpen(node) {
    if (node.name === 'pivotCache') {
      this.model = {
        cacheId: node.attributes.cacheId,
        rId: relIdOf(node),
      };
      return true;
    }
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = WorkbookPivotCacheXform;
