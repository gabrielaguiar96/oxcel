const BaseXform = require('../base-xform');

// the numbers of a break, in the form that Row.addPageBreak gives
const modelOf = attributes => {
  const model = {};
  ['id', 'max', 'man', 'min', 'pt'].forEach(name => {
    const text = attributes[name] === 'true' ? '1' : attributes[name];
    if (/^\d{1,7}$/.test(text)) model[name] = +text;
  });
  if (!model.man) delete model.man;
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
