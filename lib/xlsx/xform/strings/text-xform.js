const BaseXform = require('../base-xform');
const {escapeCodes, decodeCodes} = require('../../../utils/utils');

//   <t xml:space="preserve"> is </t>

const PRESERVE = {'xml:space': 'preserve'};

class TextXform extends BaseXform {
  get tag() {
    return 't';
  }

  render(xmlStream, model) {
    const attributes = /^\s|\n|\s$/.test(model) ? PRESERVE : undefined;
    xmlStream.leafNode('t', attributes, escapeCodes(model.toString()));
  }

  get model() {
    return decodeCodes(this._text.join(''));
  }

  parseOpen(node) {
    switch (node.name) {
      case 't':
        this._text = [];
        return true;
      default:
        return false;
    }
  }

  parseText(text) {
    this._text.push(text);
  }

  parseClose() {
    return false;
  }
}

module.exports = TextXform;
