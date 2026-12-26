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

// the range of a filter as a text, or undefined
AutoFilterXform.refOf = model => {
  // assume range
  if (!model || typeof model === 'string') return model || undefined;
  const getAddress = function(addr) {
    if (typeof addr === 'string') {
      return addr;
    }
    return colCache.getAddress(addr.row, addr.column).address;
  };

  const firstAddress = getAddress(model.from);
  const secondAddress = getAddress(model.to);
  return firstAddress && secondAddress ? `${firstAddress}:${secondAddress}` : undefined;
};

module.exports = AutoFilterXform;
