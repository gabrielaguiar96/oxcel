const BaseXform = require('../base-xform');

// An element that nobody looks into, kept as {tag, attributes, children} to write it back
class NodeXform extends BaseXform {
  render(xmlStream, {tag, attributes, children = []}) {
    xmlStream.openNode(tag, attributes);
    children.forEach(child => {
      this.render(xmlStream, child);
    });
    xmlStream.closeNode();
  }

  parseOpen({name, attributes}) {
    const node = {tag: name, attributes: {...attributes}, children: []};
    if (this.open && this.open.length) {
      this.open[this.open.length - 1].children.push(node);
    } else {
      this.model = node;
      this.open = [];
    }
    this.open.push(node);
    return true;
  }

  parseText() {}

  parseClose() {
    this.open.pop();
    return this.open.length > 0;
  }
}

module.exports = NodeXform;
