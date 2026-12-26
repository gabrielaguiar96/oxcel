const BaseXform = require('../base-xform');
const utils = require('../../../utils/utils');

const AlignmentXform = require('./alignment-xform');
const ProtectionXform = require('./protection-xform');

// <xf numFmtId="[numFmtId]" fontId="[fontId]" fillId="[fillId]" borderId="[xf.borderId]" xfId="[xfId]">
//   Optional <alignment>
//   Optional <protection>
// </xf>

// Which parts of a style count. The styles with a name and the cells that use them have what the file says
const APPLY = {
  numFmt: 'applyNumberFormat',
  font: 'applyFont',
  fill: 'applyFill',
  border: 'applyBorder',
  alignment: 'applyAlignment',
  protection: 'applyProtection',
};
const PARTS = Object.keys(APPLY);

// The checkbox of a cell with TRUE or FALSE: a number in a part of the workbook, that stays as it is
const COMPLEMENT = {
  uri: '{C7286773-470A-42A8-94C5-96B5CB345126}',
  'xmlns:xfpb': 'http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag',
};
const isComplement = name => /(?:^|:)xfComplement$/.test(name);

// Style assists translation from style model to/from xlsx
class StyleXform extends BaseXform {
  constructor(options) {
    super();

    this.xfId = !!(options && options.xfId);
    this.isNamed = !!(options && options.isNamed);
    this.map = {
      alignment: new AlignmentXform(),
      protection: new ProtectionXform(),
    };
  }

  get tag() {
    return 'xf';
  }

  render(xmlStream, model) {
    xmlStream.openNode('xf', {
      numFmtId: model.numFmtId || 0,
      fontId: model.fontId || 0,
      fillId: model.fillId || 0,
      borderId: model.borderId || 0,
    });
    if (this.xfId) {
      xmlStream.addAttribute('xfId', model.xfId || 0);
    }

    // the arrow of a field of a pivot table
    if (model.pivotButton) xmlStream.addAttribute('pivotButton', '1');
    if (model.quotePrefix) xmlStream.addAttribute('quotePrefix', '1');
    PARTS.forEach(part => {
      const value = model.apply ? model.apply[part] : (model[`${part}Id`] || model[part]) && '1';
      if (value) xmlStream.addAttribute(APPLY[part], value);
    });

    /**
     * Rendering tags causes close of XML stream.
     * Therefore adding attributes must be done before rendering tags.
     */

    if (model.alignment) {
      this.map.alignment.render(xmlStream, model.alignment);
    }
    if (model.protection) {
      this.map.protection.render(xmlStream, model.protection);
    }
    if (model.complement) {
      xmlStream.openNode('extLst');
      xmlStream.openNode('ext', COMPLEMENT);
      xmlStream.leafNode('xfpb:xfComplement', {i: model.complement});
      xmlStream.closeNode();
      xmlStream.closeNode();
    }

    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    // used during sax parsing of xml to build font object
    switch (node.name) {
      case 'xf':
        this.model = {
          numFmtId: parseInt(node.attributes.numFmtId, 10),
          fontId: parseInt(node.attributes.fontId, 10),
          fillId: parseInt(node.attributes.fillId, 10),
          borderId: parseInt(node.attributes.borderId, 10),
        };
        if (this.xfId) {
          this.model.xfId = parseInt(node.attributes.xfId, 10);
        }
        if (utils.parseBoolean(node.attributes.quotePrefix)) this.model.quotePrefix = true;
        if (utils.parseBoolean(node.attributes.pivotButton)) this.model.pivotButton = true;
        if (this.model.xfId || this.isNamed) {
          this.model.apply = {};
          PARTS.forEach(part => {
            this.model.apply[part] = node.attributes[APPLY[part]];
          });
        }
        return true;
      case 'alignment':
        this.parser = this.map.alignment;
        this.parser.parseOpen(node);
        return true;
      case 'protection':
        this.parser = this.map.protection;
        this.parser.parseOpen(node);
        return true;
      default:
        if (isComplement(node.name) && /^\d+$/.test(node.attributes.i)) this.model.complement = node.attributes.i;
        return false;
    }
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        if (this.map.protection === this.parser) {
          this.model.protection = this.parser.model;
        } else {
          this.model.alignment = this.parser.model;
        }
        this.parser = undefined;
      }
      return true;
    }
    return name !== 'xf';
  }
}

module.exports = StyleXform;
