const XmlStream = require('../../../utils/xml-stream');

// Keeps the DrawingML inside of an element as text. What the API does not know is written again as it
// was. A child that needs another part of the file, or an extension, is left out
class RawChildren {
  constructor() {
    this.xml = '';
    this.depth = 0;
  }

  open({name, attributes}) {
    if (this.depth++ === 0) {
      this.stream = new XmlStream();
      this.isLost = false;
    }
    const names = Object.keys(attributes);
    if (!name.startsWith('a:') || name === 'a:extLst' || names.some(key => key.includes(':'))) this.isLost = true;
    if (!this.isLost) this.stream.openNode(name, attributes);
  }

  text(text) {
    if (this.depth && !this.isLost && text.trim()) this.stream.writeText(text);
  }

  close() {
    if (!this.isLost) this.stream.closeNode();
    if (--this.depth === 0 && !this.isLost) this.xml += this.stream.xml;
  }
}

module.exports = RawChildren;
