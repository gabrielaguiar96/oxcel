const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');
const RawChildren = require('./raw-children');

class BlipXform extends BaseXform {
  get tag() {
    return 'a:blip';
  }

  render(xmlStream, model) {
    xmlStream.openNode(this.tag, {
      'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'r:embed': model.rId,
      cstate: 'print',
    });
    // the colors of the picture
    if (model.effects) xmlStream.writeXml(model.effects);
    xmlStream.closeNode();
    // TODO: handle a:extLst=>a:ext=>a14:useLocalDpi
  }

  parseOpen(node) {
    switch (node.name) {
      case this.tag:
        this.model = {
          rId: utils.relId(node.attributes, 'embed'),
        };
        this.raw = new RawChildren();
        return true;
      default:
        this.raw.open(node);
        return true;
    }
  }

  parseText(text) {
    this.raw.text(text);
  }

  parseClose(name) {
    switch (name) {
      case this.tag:
        if (this.raw.xml) this.model.effects = this.raw.xml;
        return false;
      default:
        this.raw.close();
        return true;
    }
  }
}

module.exports = BlipXform;
