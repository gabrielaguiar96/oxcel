const utils = require('../../../../utils/utils');
const BaseXform = require('../../base-xform');
const CompositeXform = require('../../composite-xform');

const {parseLimit} = require('../cf/rules');
const FExtXform = require('./f-ext-xform');

class CfvoExtXform extends CompositeXform {
  constructor() {
    super();

    this.map = {
      'xm:f': (this.fExtXform = new FExtXform()),
    };
  }

  get tag() {
    return 'x14:cfvo';
  }

  render(xmlStream, model) {
    xmlStream.openNode(this.tag, {
      type: model.type,
      gte: BaseXform.toBoolAttribute(model.gte, true),
    });
    if (model.value !== undefined) {
      this.fExtXform.render(xmlStream, model.value);
    }
    xmlStream.closeNode();
  }

  createNewModel({attributes}) {
    const model = {
      type: attributes.type,
    };
    if (attributes.gte !== undefined && !utils.parseBoolean(attributes.gte)) model.gte = false;
    return model;
  }

  onParserClose(name, parser) {
    switch (name) {
      case 'xm:f':
        this.model.value = parser.model ? parseLimit(parser.model) : 0;
        break;
    }
  }
}

module.exports = CfvoExtXform;
