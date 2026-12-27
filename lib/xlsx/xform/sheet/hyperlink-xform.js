const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');
const {locationOf} = require('../../hyperlinks');

class HyperlinkXform extends BaseXform {
  get tag() {
    return 'hyperlink';
  }

  render(xmlStream, model) {
    xmlStream.leafNode('hyperlink', {
      ref: model.address,
      'r:id': model.rId,
      tooltip: model.tooltip,
      location: locationOf(model.target),
    });
  }

  parseOpen(node) {
    if (node.name === 'hyperlink') {
      const {location} = node.attributes;
      this.model = {
        address: node.attributes.ref,
        // most of those with a place in the workbook have none
        rId: location ? node.attributes['r:id'] : utils.relId(node.attributes),
        tooltip: node.attributes.tooltip,
      };

      // This is an internal link
      if (location) {
        this.model.target = location;
      }
      return true;
    }
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = HyperlinkXform;
