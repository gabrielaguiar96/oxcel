const BaseXform = require('../../base-xform');
const CompositeXform = require('../../composite-xform');

const DatabarXform = require('./databar-xform');
const ExtLstRefXform = require('./ext-lst-ref-xform');
const FormulaXform = require('./formula-xform');
const ColorScaleXform = require('./color-scale-xform');
const IconSetXform = require('./icon-set-xform');
const {isPrimitive, canRender, getFormulae, getAttributes, parseAttributes} = require('./rules');

class CfRuleXform extends CompositeXform {
  constructor() {
    super();

    this.map = {
      dataBar: (this.databarXform = new DatabarXform()),
      extLst: (this.extLstRefXform = new ExtLstRefXform()),
      formula: (this.formulaXform = new FormulaXform()),
      colorScale: (this.colorScaleXform = new ColorScaleXform()),
      iconSet: (this.iconSetXform = new IconSetXform()),
    };
  }

  get tag() {
    return 'cfRule';
  }

  static isPrimitive(rule) {
    return isPrimitive(rule);
  }

  render(xmlStream, model) {
    if (isPrimitive(model) && canRender(model)) this.renderKnown(xmlStream, model);
  }

  // for one that is primitive and has what it needs
  renderKnown(xmlStream, model) {
    if (model.type === 'expression' || model.type === 'cellIs') {
      this._renderFormulas(xmlStream, model);
      return;
    }

    const {type, ...others} = getAttributes(model);
    const isStyled = !['dataBar', 'colorScale', 'iconSet'].includes(type);
    xmlStream.openNode(this.tag, {
      type,
      dxfId: isStyled ? model.dxfId : undefined,
      priority: model.priority,
      stopIfTrue: BaseXform.toBoolAttribute(model.stopIfTrue, false),
      ...others,
    });

    getFormulae(model).forEach(formula => {
      this.formulaXform.render(xmlStream, formula);
    });
    switch (type) {
      case 'dataBar':
        this.databarXform.render(xmlStream, model);
        // the id of the other half
        if (model.x14Id) this.extLstRefXform.render(xmlStream, model);
        break;
      case 'colorScale':
        this.colorScaleXform.render(xmlStream, model);
        break;
      case 'iconSet':
        this.iconSetXform.render(xmlStream, model);
        break;
    }

    xmlStream.closeNode();
  }

  // Most rules are one of these two, and a sheet can have many thousands
  _renderFormulas(xmlStream, {type, dxfId, priority, stopIfTrue, operator, formulae}) {
    const isOne = type === 'expression';
    xmlStream.openNode(
      this.tag,
      xmlStream.attribute('type', type) +
        xmlStream.attribute('dxfId', dxfId) +
        xmlStream.attribute('priority', priority) +
        xmlStream.attribute('stopIfTrue', BaseXform.toBoolAttribute(stopIfTrue, false)) +
        xmlStream.attribute('operator', isOne ? undefined : operator)
    );
    const n = isOne ? 1 : formulae.length;
    for (let i = 0; i < n; i++) this.formulaXform.render(xmlStream, formulae[i]);
    xmlStream.closeNode();
  }

  createNewModel({attributes}) {
    return {
      ...parseAttributes(attributes),
      dxfId: BaseXform.toIntValue(attributes.dxfId),
    };
  }

  onParserClose(name, parser) {
    switch (name) {
      case 'dataBar':
      case 'extLst':
      case 'colorScale':
      case 'iconSet':
        // merge parser model with ours
        Object.assign(this.model, parser.model);
        break;

      case 'formula':
        // except - formula is a string and appends to formulae
        this.model.formulae = this.model.formulae || [];
        this.model.formulae.push(parser.model);
        break;
    }
  }
}

module.exports = CfRuleXform;
