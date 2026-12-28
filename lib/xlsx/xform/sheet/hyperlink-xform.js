const utils = require('../../../utils/utils');
const lazy = require('../../../utils/lazy')({XmlStream: () => require('../../../utils/xml-stream')});
const BaseXform = require('../base-xform');
const {locationOf} = require('../../hyperlinks');

class HyperlinkXform extends BaseXform {
  get tag() {
    return 'hyperlink';
  }

  render(xmlStream, {address, rId, tooltip, target}) {
    const {attribute} = lazy.XmlStream;
    const location = locationOf(target);
    let text = address === undefined ? '' : attribute('ref', address);
    if (rId !== undefined) text += attribute('r:id', rId);
    if (tooltip !== undefined) text += attribute('tooltip', tooltip);
    if (location !== undefined) text += attribute('location', location);
    xmlStream.leafNode('hyperlink', text);
  }

  parseOpen(node) {
    if (node.name === 'hyperlink') {
      const {location, 'r:id': rId} = node.attributes;
      this.model = {
        address: node.attributes.ref,
        // a sheet may have many links, and most of those with a place in the workbook have no rel
        rId: rId !== undefined || location ? rId : utils.relId(node.attributes),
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
