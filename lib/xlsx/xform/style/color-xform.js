const BaseXform = require('../base-xform');
const {parseBoolean} = require('../../../utils/utils');

// Color encapsulates translation from color model to/from xlsx
class ColorXform extends BaseXform {
  constructor(name) {
    super();

    // this.name controls the xm node name
    this.name = name || 'color';
  }

  get tag() {
    return this.name;
  }

  render(xmlStream, model) {
    if (model) {
      if (model.argb && model.tint === undefined) {
        xmlStream.leafNode(this.name, xmlStream.attribute('rgb', model.argb));
        return true;
      }
      xmlStream.openNode(this.name);
      if (model.argb) {
        xmlStream.addAttribute('rgb', model.argb);
        // that of a theme or palette is not about the color that somebody put in its place
        const isOther = model.theme !== undefined || model.indexed !== undefined;
        if (model.tint !== undefined && !isOther) xmlStream.addAttribute('tint', model.tint);
      } else if (model.theme !== undefined) {
        xmlStream.addAttribute('theme', model.theme);
        if (model.tint !== undefined) {
          xmlStream.addAttribute('tint', model.tint);
        }
      } else if (model.indexed !== undefined) {
        xmlStream.addAttribute('indexed', model.indexed);
        if (model.tint !== undefined) xmlStream.addAttribute('tint', model.tint);
      } else {
        xmlStream.addAttribute('auto', '1');
      }
      xmlStream.closeNode();
      return true;
    }
    return false;
  }

  parseOpen(node) {
    if (node.name === this.name) {
      if (node.attributes.rgb) {
        this.model = {argb: node.attributes.rgb};
      } else if (node.attributes.theme) {
        this.model = {theme: parseInt(node.attributes.theme, 10)};
      } else if (node.attributes.indexed) {
        this.model = {indexed: parseInt(node.attributes.indexed, 10)};
      } else if (parseBoolean(node.attributes.auto)) {
        this.model = {auto: true};
      } else {
        this.model = undefined;
      }
      if (this.model && !this.model.auto && node.attributes.tint) {
        this.model.tint = parseFloat(node.attributes.tint);
      }
      return true;
    }
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = ColorXform;
