const BaseXform = require('../base-xform');
const findMedium = require('../../find-medium');
const {chartFrame} = require('../../chart/xml');

// that the picture may change in a protected sheet, and that it is not on paper
const CLIENT = ['fLocksWithSheet', 'fPrintsWithSheet'];
const NO_CLIENT = {attributes: {}};

const mediumOf = (rId, options) => {
  const rel = options.rels[rId];
  return rel && options.media[findMedium(rel.Target, options.mediaIndex)];
};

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

  renderClientData(xmlStream, {picture}) {
    xmlStream.leafNode('xdr:clientData', picture && picture.clientData);
  }

  // `clientData` of a picture has only what is not the default
  pictureOf({attributes}) {
    const {model} = this.map['xdr:pic'];
    if (attributes.fLocksWithSheet === undefined && attributes.fPrintsWithSheet === undefined) return model;
    const names = CLIENT.filter(name => ['0', 'false'].includes(attributes[name]));
    if (model && names.length) model.clientData = Object.fromEntries(names.map(name => [name, '0']));
    return model;
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case this.tag:
        this.reset();
        this.client = NO_CLIENT;
        this.model = {
          range: {
            editAs: node.attributes.editAs || this.defaultEditAs,
          },
        };
        break;
      case 'xdr:clientData':
        this.client = node;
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
    if (!model) return undefined;
    const svg = model.svgRId && mediumOf(model.svgRId, options);
    if (svg) model.svgId = svg.index;
    return model.rId ? mediumOf(model.rId, options) : undefined;
  }
}

module.exports = BaseCellAnchorXform;
