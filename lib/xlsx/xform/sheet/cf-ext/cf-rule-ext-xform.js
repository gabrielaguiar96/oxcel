const uuid = require('../../../../utils/uuid');
const BaseXform = require('../../base-xform');
const CompositeXform = require('../../composite-xform');

const DxfXform = require('../../style/dxf-xform');
const {isExt, canRender, getFormulae, getAttributes, parseAttributes} = require('../cf/rules');
const ColorScaleExtXform = require('./color-scale-ext-xform');
const DatabarExtXform = require('./databar-ext-xform');
const FExtXform = require('./f-ext-xform');
const IconSetExtXform = require('./icon-set-ext-xform');

const newId = () => `{${uuid()}}`.toUpperCase();

class CfRuleExtXform extends CompositeXform {
  constructor() {
    super();

    this.map = {
      'xm:f': (this.fExtXform = new FExtXform()),
      'x14:colorScale': (this.colorScaleXform = new ColorScaleExtXform()),
      'x14:dxf': (this.dxfXform = new DxfXform('x14:dxf')),
      'x14:dataBar': (this.databarXform = new DatabarExtXform()),
      'x14:iconSet': (this.iconSetXform = new IconSetExtXform()),
    };
  }

  get tag() {
    return 'x14:cfRule';
  }

  static isExt(rule) {
    return isExt(rule);
  }

  prepare(model, options) {
    if (isExt(model)) {
      model.x14Id = newId();
      if (model.style && options && options.styles) options.styles.addDxfNumFmt(model.style);
    }
  }

  render(xmlStream, model) {
    if (!isExt(model) || !canRender(model)) {
      return;
    }

    const {type, ...others} = getAttributes(model);
    xmlStream.openNode(this.tag, {
      type,
      // the other half of a bar has it
      priority: type === 'dataBar' ? undefined : model.priority,
      stopIfTrue: type === 'dataBar' ? undefined : BaseXform.toBoolAttribute(model.stopIfTrue, false),
      ...others,
      id: model.x14Id || newId(),
    });

    getFormulae(model).forEach(formula => {
      this.fExtXform.render(xmlStream, formula);
    });
    switch (type) {
      case 'dataBar':
        this.databarXform.render(xmlStream, model);
        break;
      case 'iconSet':
        this.iconSetXform.render(xmlStream, model);
        break;
      case 'colorScale':
        this.colorScaleXform.render(xmlStream, model);
        break;
      default:
        if (model.style) this.dxfXform.render(xmlStream, model.style);
        break;
    }

    xmlStream.closeNode();
  }

  createNewModel({attributes}) {
    return {
      ...parseAttributes(attributes),
      // the id says that the rule goes back to the extensions
      x14Id: attributes.id || newId(),
    };
  }

  onParserClose(name, parser) {
    switch (name) {
      case 'xm:f':
        this.model.formulae = this.model.formulae || [];
        this.model.formulae.push(parser.model);
        break;
      case 'x14:dxf':
        this.model.style = parser.model;
        break;
      default:
        Object.assign(this.model, parser.model);
        break;
    }
  }
}

module.exports = CfRuleExtXform;
