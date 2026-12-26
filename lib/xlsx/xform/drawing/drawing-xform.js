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

const hex = (value, length) => value.toString(16).toUpperCase().padStart(length, '0');
const BYTES = Array.from({length: 256}, (_, i) => hex(i, 2));
// two of these numbers have the last byte first
const swapped = (value, bytes) => {
  let digits = '';
  let left = value;
  for (let i = 0; i < bytes; i++) {
    digits += BYTES[left % 256];
    left = Math.floor(left / 256);
  }
  return digits;
};

// Excel says the sheet and the shape with it. The shapes of the file have one already
const creationIdOf = (drawingNo, id, taken) => {
  const end = `-0008-0000-${swapped((drawingNo - 1) % 65536, 2)}-0000${swapped(id, 4)}}`;
  if (!taken.size) return `{00000000${end}`;
  for (let n = 0; ; n++) {
    const creationId = `{${hex(n, 8)}${end}`;
    if (!taken.has(creationId)) return creationId;
  }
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

  prepare(model, options) {
    // shapes that came with the file have ids already
    const taken = new Set();
    model.anchors.forEach(({ids}) => (ids || []).forEach(id => taken.add(id)));
    const creationIds = new Set();
    model.anchors.forEach(({xml}) =>
      ((xml && xml.match(/\{[-\dA-Fa-f]{36}\}/g)) || []).forEach(id => creationIds.add(id.toUpperCase()))
    );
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
      if (options.drawingNo) {
        item.picture.creationId = creationIdOf(options.drawingNo, item.picture.index, creationIds);
      }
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

module.exports = DrawingXform;
