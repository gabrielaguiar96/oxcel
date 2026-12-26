const utils = require('../../../../utils/utils');
const BaseXform = require('../../base-xform');
const {parseLimit} = require('./rules');

class CfvoXform extends BaseXform {
  get tag() {
    return 'cfvo';
  }

  render(xmlStream, model) {
    xmlStream.leafNode(this.tag, {
      type: model.type,
      val: model.value,
      gte: BaseXform.toBoolAttribute(model.gte, true),
    });
  }

  parseOpen(node) {
    const {type, val, gte} = node.attributes;
    this.model = {
      type,
      value: val ? parseLimit(val) : undefined,
    };
    if (gte !== undefined && !utils.parseBoolean(gte)) this.model.gte = false;
  }

  parseClose(name) {
    return name !== this.tag;
  }
}

module.exports = CfvoXform;
