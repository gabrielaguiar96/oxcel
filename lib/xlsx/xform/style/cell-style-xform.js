const BaseXform = require('../base-xform');

const ATTRIBUTES = ['name', 'xfId', 'builtinId', 'iLevel', 'hidden', 'customBuiltin'];

// The name of a style: <cellStyle name="[name]" xfId="[place in cellStyleXfs]" builtinId="[n]"/>
class CellStyleXform extends BaseXform {
  get tag() {
    return 'cellStyle';
  }

  render(xmlStream, model) {
    xmlStream.leafNode('cellStyle', model);
  }

  parseOpen({name, attributes}) {
    if (name === 'cellStyle') {
      this.model = {};
      ATTRIBUTES.forEach(key => {
        if (attributes[key] !== undefined) this.model[key] = attributes[key];
      });
    }
    return true;
  }

  parseText() {}

  parseClose(name) {
    return name !== 'cellStyle';
  }
}

module.exports = CellStyleXform;
