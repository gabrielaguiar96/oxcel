const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

class WorksheetXform extends BaseXform {
  render(xmlStream, model) {
    const {id, name, state, rId} = model;
    const attributes = xmlStream.attribute('sheetId', id) + xmlStream.attribute('name', name) + xmlStream.attribute('state', state);
    xmlStream.leafNode('sheet', attributes + xmlStream.attribute('r:id', rId));
  }

  parseOpen(node) {
    if (node.name === 'sheet') {
      this.model = {
        name: node.attributes.name,
        id: parseInt(node.attributes.sheetId, 10),
        state: node.attributes.state,
        rId: utils.relId(node.attributes),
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

module.exports = WorksheetXform;
