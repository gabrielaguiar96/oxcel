const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

class TableStyleInfoXform extends BaseXform {
  get tag() {
    return 'tableStyleInfo';
  }

  render(xmlStream, model) {
    const flag = (name, isOn) => ` ${name}="${isOn ? 1 : 0}"`;
    xmlStream.leafNode(
      this.tag,
      xmlStream.attribute('name', model.theme || undefined) +
        flag('showFirstColumn', model.showFirstColumn) +
        flag('showLastColumn', model.showLastColumn) +
        flag('showRowStripes', model.showRowStripes) +
        flag('showColumnStripes', model.showColumnStripes)
    );
    return true;
  }

  parseOpen(node) {
    if (node.name === this.tag) {
      const {attributes} = node;
      this.model = {
        theme: attributes.name ? attributes.name : null,
        showFirstColumn: utils.parseBoolean(attributes.showFirstColumn),
        showLastColumn: utils.parseBoolean(attributes.showLastColumn),
        showRowStripes: utils.parseBoolean(attributes.showRowStripes),
        showColumnStripes: utils.parseBoolean(attributes.showColumnStripes),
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

module.exports = TableStyleInfoXform;
