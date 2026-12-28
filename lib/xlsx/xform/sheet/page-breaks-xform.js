const BaseXform = require('../base-xform');

// undefined for one that is not a number of a few digits
const numberOfOther = text => {
  if (!text || text.length > 7) return undefined;
  if (text === 'true') return 1;
  let number = 0;
  for (let i = 0; i < text.length; i++) {
    const digit = text.charCodeAt(i) - 48;
    if (!(digit >= 0 && digit < 10)) return undefined;
    number = (number * 10) + digit;
  }
  return number;
};

// Almost all are as JavaScript writes a number. The loop above is not here: V8 puts this in `modelOf` three times
const numberOf = text => {
  const number = text >>> 0; // eslint-disable-line no-bitwise
  return number < 1e7 && `${number}` === text ? number : numberOfOther(text);
};

const addTo = (model, name, text) => {
  const number = numberOf(text);
  if (number !== undefined) model[name] = number;
};

// The numbers of a break, in the form that Row.addPageBreak gives. With a loop over the names, Bun took longer to make
// fast code of this than to read a thousand of them
const modelOf = attributes => {
  const model = {};
  const id = numberOf(attributes.id);
  const max = numberOf(attributes.max);
  const man = numberOf(attributes.man);
  if (id !== undefined) model.id = id;
  if (max !== undefined) model.max = max;
  if (man) model.man = man;
  // these are rare
  if (attributes.min !== undefined) addTo(model, 'min', attributes.min);
  if (attributes.pt !== undefined) addTo(model, 'pt', attributes.pt);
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
