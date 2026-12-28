const lazy = require('../../../utils/lazy')({XmlStream: () => require('../../../utils/xml-stream')});
const BaseXform = require('../base-xform');

class RelationshipXform extends BaseXform {
  render(xmlStream, model) {
    const names = Object.keys(model);
    // a sheet may have thousands of links, whose long type is the same
    const {Id, Type} = model;
    const isUsual = names[0] === 'Id' && names[1] === 'Type' && Id !== undefined && Type !== undefined;
    if (!isUsual) return xmlStream.leafNode('Relationship', model);
    const {attribute} = lazy.XmlStream;
    if (Type !== this.type) {
      this.type = Type;
      this.typeText = attribute('Type', Type);
    }
    let text = attribute('Id', Id) + this.typeText;
    for (let i = 2; i < names.length; i++) {
      const value = model[names[i]];
      if (value !== undefined) text += attribute(names[i], value);
    }
    return xmlStream.leafNode('Relationship', text);
  }

  parseOpen(node) {
    switch (node.name) {
      case 'Relationship':
        this.model = node.attributes;
        return true;
      default:
        return false;
    }
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = RelationshipXform;
