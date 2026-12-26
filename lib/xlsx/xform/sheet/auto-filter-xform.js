const colCache = require('../../../utils/col-cache');
const BaseXform = require('../base-xform');

class AutoFilterXform extends BaseXform {
  get tag() {
    return 'autoFilter';
  }

  render(xmlStream, model) {
    const ref = AutoFilterXform.refOf(model);
    if (ref) xmlStream.leafNode('autoFilter', {ref});
  }

  parseOpen(node) {
    if (node.name === 'autoFilter') {
      this.model = node.attributes.ref;
    }
  }
}

const addressOf = place =>
  typeof place === 'string' ? place : colCache.getAddress(place.row, place.column).address;

// the range of a filter as a text, or undefined
AutoFilterXform.refOf = model => {
  if (!model || typeof model === 'string') return model || undefined;
  const from = addressOf(model.from);
  const to = addressOf(model.to);
  return from && to ? `${from}:${to}` : undefined;
};

module.exports = AutoFilterXform;
