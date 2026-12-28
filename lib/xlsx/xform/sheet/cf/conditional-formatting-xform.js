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
    const {ref, rules} = model;
    // without a primitive rule there is nothing to write
    let isOpen = false;
    for (let i = 0; i < rules.length; i++) {
      const rule = rules[i];
      if (isPrimitive(rule)) {
        if (rule.ref !== ref) rule.ref = ref;
        if (canRender(rule)) {
          if (!isOpen) xmlStream.openNode(this.tag, {sqref: ref});
          isOpen = true;
          this.map.cfRule.renderKnown(xmlStream, rule);
        }
      }
    }
    if (isOpen) xmlStream.closeNode();
  }

  createNewModel({attributes}) {
    return {
      ref: attributes.sqref,
      rules: [],
    };
  }

  onParserClose(name, parser) {
    this.model.rules.push(parser.model);
  }
}

module.exports = ConditionalFormattingXform;
