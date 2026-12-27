const BaseXform = require('../base-xform');

const CREATION_ID = 'http://schemas.microsoft.com/office/drawing/2014/main';
const DECORATIVE =
  '<a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}">' +
  '<adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext>';

class ExtLstXform extends BaseXform {
  get tag() {
    return 'a:extLst';
  }

  render(xmlStream, {creationId = '{00000000-0008-0000-0000-000002000000}', decorative} = {}) {
    const id = `<a16:creationId xmlns:a16="${CREATION_ID}" id="${creationId}"/>`;
    const more = decorative ? DECORATIVE : '';
    xmlStream.writeXml(
      `<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">${id}</a:ext>${more}</a:extLst>`
    );
  }

  parseOpen(node) {
    switch (node.name) {
      case this.tag:
        this.model = null;
        return true;
      case 'adec:decorative':
        // a picture without a meaning, that a screen reader does not read
        if (BaseXform.toBoolValue(node.attributes.val, false)) this.model = {decorative: true};
        return true;
      default:
        return true;
    }
  }

  parseText() {}

  parseClose(name) {
    switch (name) {
      case this.tag:
        return false;
      default:
        // unprocessed internal nodes
        return true;
    }
  }
}

module.exports = ExtLstXform;
