const BaseXform = require('../base-xform');

// `isDouble` is for a number that may have a fraction, and is not rendered if it is zero
class IntegerXform extends BaseXform {
  constructor(options) {
    super();

    this.tag = options.tag;
    this.attr = options.attr;
    this.attrs = options.attrs;

    // option to render zero
    this.zero = options.zero;
    this.isDouble = options.isDouble;
    // for a code: 0 is one of them, and it is rendered if the model has it
    this.isCode = options.isCode;
  }

  render(xmlStream, model) {
    // int is different to float in that zero is not rendered
    if (model || this.zero || (this.isCode && model === 0)) {
      if (this.attr && !this.attrs) {
        xmlStream.leafNode(this.tag, xmlStream.attribute(this.attr, model));
        return;
      }
      xmlStream.openNode(this.tag);
      if (this.attrs) {
        xmlStream.addAttributes(this.attrs);
      }
      if (this.attr) {
        xmlStream.addAttribute(this.attr, model);
      } else {
        xmlStream.writeText(model);
      }
      xmlStream.closeNode();
    }
  }

  toNumber(text) {
    return this.isDouble ? parseFloat(text) : parseInt(text, 10);
  }

  parseOpen(node) {
    if (node.name === this.tag) {
      if (this.attr) {
        this.model = this.toNumber(node.attributes[this.attr]);
      } else {
        this.text = [];
      }
      return true;
    }
    return false;
  }

  parseText(text) {
    if (!this.attr) {
      this.text.push(text);
    }
  }

  parseClose() {
    if (!this.attr) {
      this.model = this.toNumber(this.text.join('') || 0);
    }
    return false;
  }
}

module.exports = IntegerXform;
