const {rootOf, innerOf, tagOf} = require('./xml');

// A part of the file with a list. More go behind what it has
class KeptList {
  constructor(part) {
    this.part = part;
    this.xml = Buffer.from(part.data).toString();
    this.root = rootOf(this.xml);
    this.count = this.root ? innerOf(this.xml, this.root).length : 0;
  }

  with(more, count) {
    const {xml, root} = this;
    const attributes = new Map(root.attributes);
    if (attributes.has('count')) attributes.set('count', String(this.count + count));
    const content = (root.isEmpty ? '' : xml.slice(root.open, root.close)) + more;
    return Buffer.from(xml.slice(0, root.start) + tagOf(root.name, attributes, content) + xml.slice(root.end));
  }
}

module.exports = KeptList;
