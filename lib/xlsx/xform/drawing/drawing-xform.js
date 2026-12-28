const BaseXform = require('../base-xform');
const lazy = require('../../../utils/lazy')({
  colCache: () => require('../../../utils/col-cache'),
  XmlStream: () => require('../../../utils/xml-stream'),
  TwoCellAnchorXform: () => require('./two-cell-anchor-xform'),
  OneCellAnchorXform: () => require('./one-cell-anchor-xform'),
});

function getAnchorType(model) {
  const range = typeof model.range === 'string' ? lazy.colCache.decode(model.range) : model.range;

  return range.br ? 'xdr:twoCellAnchor' : 'xdr:oneCellAnchor';
}

// Excel on the web keeps the pictures that it drew by this id, for all the files. With the ids that Excel gives
// by the sheet and the shape, it shows the picture of another file at times. So a file has its own numbers, and a
// picture adds one to the first. They are no secret, and `crypto` made a file with many small pictures 8% slower
const digits = (value, length) => value.toString(16).padStart(length, '0').slice(-length).toUpperCase();
const random = length => digits(Math.floor(Math.random() * 0x100000000), length);
const newIds = () => {
  let next = Math.floor(Math.random() * 0x80000000);
  const rest = `-${random(4)}-4${random(3)}-8${random(3)}-${digits(Date.now(), 6)}${random(6)}}`;
  return () => `{${digits(next++, 8)}${rest}`;
};

const Anchors = BaseXform.lazyMap({
  'xdr:twoCellAnchor': () => new lazy.TwoCellAnchorXform(),
  'xdr:oneCellAnchor': () => new lazy.OneCellAnchorXform(),
});

class DrawingXform extends BaseXform {
  constructor() {
    super();

    this.map = new Anchors(this);
  }

  prepare(model, {newId} = {}) {
    // shapes that came with the file have ids already
    const taken = new Set();
    model.anchors.forEach(({ids}) => (ids || []).forEach(id => taken.add(id)));
    let index = 0;
    model.anchors.forEach(item => {
      if (item.xml) return;
      while (taken.has(index + 1)) index++;
      item.anchorType = getAnchorType(item);
      if (item.chart) {
        item.chart.id = ++index;
        return;
      }
      const anchor = this.map[item.anchorType];
      anchor.prepare(item, {index: index++});
      if (newId) item.picture.creationId = newId();
    });
  }

  get tag() {
    return 'xdr:wsDr';
  }

  render(xmlStream, model) {
    xmlStream.openXml(lazy.XmlStream.StdDocAttributes);
    xmlStream.openNode(this.tag, DrawingXform.DRAWING_ATTRIBUTES);

    model.anchors.forEach(item => {
      if (item.xml) {
        xmlStream.writeXml(item.xml);
        return;
      }
      const anchor = this.map[item.anchorType];
      anchor.render(xmlStream, item);
    });

    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case this.tag:
        this.reset();
        this.model = {
          anchors: [],
        };
        break;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
        }
        break;
    }
    return true;
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.model.anchors.push(this.parser.model);
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        return false;
      default:
        // could be some unrecognised tags
        return true;
    }
  }

  reconcile(model, options) {
    model.anchors.forEach(anchor => {
      if (anchor.br) {
        this.map['xdr:twoCellAnchor'].reconcile(anchor, options);
      } else {
        this.map['xdr:oneCellAnchor'].reconcile(anchor, options);
      }
    });
  }
}

DrawingXform.DRAWING_ATTRIBUTES = {
  'xmlns:xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
};

// a function that gives an id to each picture of a file
DrawingXform.newIds = newIds;

module.exports = DrawingXform;
