const utils = require('../../../../utils/utils');
const BaseXform = require('../../base-xform');
const CompositeXform = require('../../composite-xform');

const ColorXform = require('../../style/color-xform');
const CfvoXform = require('./cfvo-xform');

// the bar that Excel makes
const CFVO = [{type: 'min'}, {type: 'max'}];
const COLOR = {argb: 'FF638EC6'};
// only the extensions know these
const TYPES = {autoMin: 'min', autoMax: 'max'};

class DatabarXform extends CompositeXform {
  constructor() {
    super();

    this.map = {
      cfvo: (this.cfvoXform = new CfvoXform()),
      color: (this.colorXform = new ColorXform()),
    };
  }

  get tag() {
    return 'dataBar';
  }

  render(xmlStream, model) {
    xmlStream.openNode(this.tag, {
      showValue: BaseXform.toBoolAttribute(model.showValue, true),
    });

    (model.cfvo || CFVO).forEach(cfvo => {
      this.cfvoXform.render(xmlStream, TYPES[cfvo.type] ? {type: TYPES[cfvo.type]} : cfvo);
    });
    this.colorXform.render(xmlStream, model.color || COLOR);

    xmlStream.closeNode();
  }

  createNewModel({attributes}) {
    const model = {
      cfvo: [],
    };
    if (attributes.showValue !== undefined) model.showValue = utils.parseBoolean(attributes.showValue);
    return model;
  }

  onParserClose(name, parser) {
    switch (name) {
      case 'cfvo':
        this.model.cfvo.push(parser.model);
        break;
      case 'color':
        this.model.color = parser.model;
        break;
    }
  }
}

DatabarXform.CFVO = CFVO;

module.exports = DatabarXform;
