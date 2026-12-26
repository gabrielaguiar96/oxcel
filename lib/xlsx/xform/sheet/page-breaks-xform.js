const BaseXform = require('../base-xform');

const NAMES = ['id', 'max', 'man', 'min', 'pt'];

// the numbers of a break, in the form that Row.addPageBreak gives
const modelOf = attributes => {
  const model = {};
  for (const name of NAMES) {
    const text = attributes[name];
    if (text !== undefined) {
      const isOne = text === '1' || text === 'true';
      const number = isOne ? 1 : +text;
      if ((isOne || /^\d{1,7}$/.test(text)) && (number || name !== 'man')) model[name] = number;
    }
  }
  return model;
};

class PageBreaksXform extends BaseXform {
  get tag() {
    return 'brk';
  }

  render(xmlStream, model) {
    xmlStream.leafNode('brk', model);
  }

  parseOpen(node) {
    if (node.name === 'brk') {
      this.model = modelOf(node.attributes);
      return true;
    }
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = PageBreaksXform;
