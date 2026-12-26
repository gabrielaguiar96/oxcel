const CompositeXform = require('../../composite-xform');

const CfRuleXform = require('./cf-rule-xform');
const {isPrimitive, canRender} = require('./rules');

class ConditionalFormattingXform extends CompositeXform {
  constructor() {
    super();

    this.map = {
      cfRule: new CfRuleXform(),
    };
  }

  get tag() {
    return 'conditionalFormatting';
  }

  render(xmlStream, model) {
    // if there are no primitive rules, exit now
    const rules = model.rules.filter(rule => {
      if (!isPrimitive(rule)) return false;
      rule.ref = model.ref;
      return canRender(rule);
    });
    if (!rules.length) {
      return;
    }

    xmlStream.openNode(this.tag, model.pivot ? {pivot: '1', sqref: model.ref} : {sqref: model.ref});

    rules.forEach(rule => {
      this.map.cfRule.render(xmlStream, rule);
    });

    xmlStream.closeNode();
  }

  createNewModel({attributes}) {
    return {
      ref: attributes.sqref,
      // of a pivot table, and then Excel changes the cells with the table
      ...(CompositeXform.toBoolValue(attributes.pivot) && {pivot: true}),
      rules: [],
    };
  }

  onParserClose(name, parser) {
    this.model.rules.push(parser.model);
  }
}

module.exports = ConditionalFormattingXform;
