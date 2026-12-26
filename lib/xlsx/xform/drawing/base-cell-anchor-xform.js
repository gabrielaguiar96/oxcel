const BaseXform = require('../base-xform');
const findMedium = require('../../find-medium');
const {chartFrame} = require('../../chart/xml');

class BaseCellAnchorXform extends BaseXform {
  // a picture, or a chart of `addChart`
  renderContent(xmlStream, {picture, chart}) {
    if (chart) {
      const {id, name = `Chart ${id}`, rId, descr} = chart;
      xmlStream.writeXml(chartFrame(id, name, rId, {descr}));
    } else {
      this.map['xdr:pic'].render(xmlStream, picture);
    }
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
          range: {
            editAs: node.attributes.editAs || this.defaultEditAs,
          },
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

  reconcilePicture(model, options) {
    if (model && model.rId) {
      const rel = options.rels[model.rId];
      return rel && options.media[findMedium(rel.Target, options.mediaIndex)];
    }
    return undefined;
  }
}

module.exports = BaseCellAnchorXform;
