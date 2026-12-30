const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');
const RawChildren = require('./raw-children');

// The same picture as SVG. Who does not know it shows the other one
const svgOf = rId =>
  '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">' +
  `<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${rId}"/>` +
  '</a:ext></a:extLst>';

const RELATIONS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

class BlipXform extends BaseXform {
  get tag() {
    return 'a:blip';
  }

  render(xmlStream, model) {
    // the colors of the picture
    const inside = (model.effects || '') + (model.svgRId ? svgOf(model.svgRId) : '');
    const start = `<a:blip ${RELATIONS}${xmlStream.attribute('r:embed', model.rId)} cstate="print"`;
    xmlStream.writeXml(inside ? `${start}>${inside}</a:blip>` : `${start}/>`);
    // TODO: handle a:extLst=>a:ext=>a14:useLocalDpi
  }

  parseOpen(node) {
    switch (node.name) {
      case this.tag:
        this.model = {
          rId: utils.relId(node.attributes, 'embed'),
        };
        this.raw = new RawChildren();
        return true;
      default:
        if (node.name.endsWith(':svgBlip') && node.attributes['r:embed']) this.model.svgRId = node.attributes['r:embed'];
        this.raw.open(node);
        return true;
    }
  }

  parseText(text) {
    this.raw.text(text);
  }

  parseClose(name) {
    switch (name) {
      case this.tag:
        if (this.raw.xml) this.model.effects = this.raw.xml;
        return false;
      default:
        this.raw.close();
        return true;
    }
  }
}

module.exports = BlipXform;
