const BaseXform = require('../base-xform');

const NAMES = ['id', 'max', 'man', 'min', 'pt'];

// undefined for one that is not a number of a few digits
const numberOf = text => {
  if (!text || text.length > 7) return undefined;
  let number = 0;
  for (let i = 0; i < text.length; i++) {
    const digit = text.charCodeAt(i) - 48;
    if (!(digit >= 0 && digit < 10)) return undefined;
    number = (number * 10) + digit;
  }
  return number;
};

// the numbers of a break, in the form that Row.addPageBreak gives
const modelOf = attributes => {
  const model = {};
  for (let i = 0; i < NAMES.length; i++) {
    const name = NAMES[i];
    const text = attributes[name];
    if (text !== undefined) {
      const number = text === 'true' ? 1 : numberOf(text);
      if (number !== undefined && (number || name !== 'man')) model[name] = number;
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
