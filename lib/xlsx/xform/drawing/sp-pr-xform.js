const BaseXform = require('../base-xform');
const RawChildren = require('./raw-children');

const RECTANGLE = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';

// How a picture is turned and what is around it
class SpPrXform extends BaseXform {
  get tag() {
    return 'xdr:spPr';
  }

  render(xmlStream, {rot, flipH, flipV, box, shape = ''}) {
    const {x, y, cx, cy} = box || {x: 0, y: 0, cx: 0, cy: 0};
    const turned = rot || flipH || flipV ? xmlStream.toText({rot, flipH, flipV}) : '';
    const rest = shape && /^<a:(prst|cust)Geom\b/.test(shape) ? shape : RECTANGLE + shape;
    const place = `<a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>`;
    // in one piece: a sheet can have thousands of pictures
    xmlStream.writeXml(`<xdr:spPr><a:xfrm${turned}>${place}</a:xfrm>${rest}</xdr:spPr>`);
  }

  parseOpen(node) {
    const {name, attributes} = node;
    if (name === this.tag && !this.raw) {
      this.model = {};
      this.raw = new RawChildren();
    } else if (!this.raw.depth && (this.isInXfrm || name === 'a:xfrm')) {
      if (name === 'a:xfrm') {
        this.isInXfrm = true;
        if (/^-?[1-9]\d{0,8}$/.test(attributes.rot)) this.model.rot = attributes.rot;
        ['flipH', 'flipV'].forEach(key => {
          if (/^(1|true)$/.test(attributes[key])) this.model[key] = '1';
        });
      } else if (name === 'a:ext') {
        const [width, height] = [attributes.cx, attributes.cy].map(Number);
        if (width > 0 && height > 0) this.model.size = {width, height};
      }
    } else {
      this.raw.open(node);
    }
    return true;
  }

  parseText(text) {
    this.raw.text(text);
  }

  parseClose(name) {
    if (this.raw.depth) {
      this.raw.close();
    } else if (name === 'a:xfrm') {
      this.isInXfrm = false;
    } else if (name === this.tag) {
      const {xml} = this.raw;
      if (xml && xml !== RECTANGLE) this.model.shape = xml;
      this.raw = undefined;
      return false;
    }
    return true;
  }
}

module.exports = SpPrXform;
