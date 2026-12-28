const BaseXform = require('../base-xform');

const {EMU_PER_PIXEL, toEmu} = require('../../../utils/sheet-sizes');

class ExtXform extends BaseXform {
  constructor(options) {
    super();

    this.tag = options.tag;
    this.map = {};
  }

  render(xmlStream, model) {
    xmlStream.leafNode(this.tag, {cx: toEmu(model.width), cy: toEmu(model.height)});
  }

  parseOpen(node) {
    if (node.name === this.tag) {
      this.model = {
        width: parseInt(node.attributes.cx || '0', 10) / EMU_PER_PIXEL,
        height: parseInt(node.attributes.cy || '0', 10) / EMU_PER_PIXEL,
      };
      return true;
    }
    return false;
  }

  parseText(/* text */) {}

  parseClose(/* name */) {
    return false;
  }
}

module.exports = ExtXform;
