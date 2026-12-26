const BaseXform = require('../base-xform');
const HlickClickXform = require('./hlink-click-xform');
const ExtLstXform = require('./ext-lst-xform');

class CNvPrXform extends BaseXform {
  constructor() {
    super();

    this.map = {
      'a:hlinkClick': new HlickClickXform(),
      'a:extLst': new ExtLstXform(),
    };
  }

  get tag() {
    return 'xdr:cNvPr';
  }

  render(xmlStream, model) {
    xmlStream.openNode(this.tag, {
      id: model.index,
      name: model.name || `Picture ${model.index}`,
      descr: model.descr,
      hidden: model.hidden,
      title: model.title,
    });
    this.map['a:hlinkClick'].render(xmlStream, model);
    this.map['a:extLst'].render(xmlStream, model);
    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }

    switch (node.name) {
      case this.tag:
        this.reset();
        this.attributes = {};
        ['name', 'descr', 'hidden', 'title'].forEach(key => {
          const value = node.attributes[key];
          if (value) this.attributes[key] = value;
        });
        // the name that a picture gets here
        if (/^Picture \d+$/.test(this.attributes.name)) delete this.attributes.name;
        if (/^(0|false)$/.test(this.attributes.hidden)) delete this.attributes.hidden;
        break;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
        }
        break;
    }
    return true;
  }

  parseText() {}

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        this.model = Object.assign(this.attributes, this.map['a:hlinkClick'].model, this.map['a:extLst'].model);
        return false;
      default:
        return true;
    }
  }
}

module.exports = CNvPrXform;
