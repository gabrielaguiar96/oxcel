const utils = require('../../../../utils/utils');
const BaseXform = require('../../base-xform');
const CompositeXform = require('../../composite-xform');

const ColorXform = require('../../style/color-xform');
const CfvoXform = require('./cfvo-xform');
const {isExt} = require('./rules');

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
    // with a part in the extensions, the lengths are there
    const {minLength, maxLength} = isExt({...model, type: 'dataBar'}) ? {} : model;
    xmlStream.openNode(this.tag, {
      minLength: BaseXform.toIntAttribute(minLength, 10),
      maxLength: BaseXform.toIntAttribute(maxLength, 90),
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
    ['minLength', 'maxLength'].forEach(name => {
      const length = BaseXform.toIntValue(attributes[name]);
      if (length !== undefined) model[name] = length;
    });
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
