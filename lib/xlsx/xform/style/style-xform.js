const BaseXform = require('../base-xform');
const utils = require('../../../utils/utils');

const lazy = require('../../../utils/lazy')({
  XmlStream: () => require('../../../utils/xml-stream'),
  AlignmentXform: () => require('./alignment-xform'),
  ProtectionXform: () => require('./protection-xform'),
});

const StyleMap = BaseXform.lazyMap({
  alignment: () => new lazy.AlignmentXform(),
  protection: () => new lazy.ProtectionXform(),
});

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
const complementOf = i =>
  '<extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" ' +
  'xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">' +
  `<xfpb:xfComplement${lazy.XmlStream.attribute('i', i)}/></ext></extLst>`;
const isComplement = name => /(?:^|:)xfComplement$/.test(name);

const textOf = ({xfId, map}, model) => {
  const {numFmtId = 0, fontId = 0, fillId = 0, borderId = 0, apply, alignment, protection} = model;
  let text = ` numFmtId="${numFmtId || 0}" fontId="${fontId || 0}"`;
  text += ` fillId="${fillId || 0}" borderId="${borderId || 0}"`;
  if (xfId) text += ` xfId="${model.xfId || 0}"`;
  // the arrow of a field of a pivot table
  if (model.pivotButton) text += ' pivotButton="1"';
  if (model.quotePrefix) text += ' quotePrefix="1"';
  if (apply) {
    PARTS.forEach(part => {
      if (apply[part]) text += lazy.XmlStream.attribute(APPLY[part], apply[part]);
    });
  } else {
    // in the order of PARTS
    if (numFmtId) text += ' applyNumberFormat="1"';
    if (fontId) text += ' applyFont="1"';
    if (fillId) text += ' applyFill="1"';
    if (borderId) text += ' applyBorder="1"';
    if (alignment) text += ' applyAlignment="1"';
    if (protection) text += ' applyProtection="1"';
  }
  let inner =
    (alignment ? map.alignment.toXml(alignment) : '') + (protection ? map.protection.toXml(protection) : '');
  if (model.complement) inner += complementOf(model.complement);
  return inner ? `<xf${text}>${inner}</xf>` : `<xf${text}/>`;
};

// Style assists translation from style model to/from xlsx
class StyleXform extends BaseXform {
  constructor(options) {
    super();

    this.xfId = !!(options && options.xfId);
    this.isNamed = !!(options && options.isNamed);
    this.map = new StyleMap(this);
  }

  get tag() {
    return 'xf';
  }

  render(xmlStream, model) {
    xmlStream.writeXml(textOf(this, model));
  }

  // a new one for each of thousands of styles, so without a stream
  toXml(model) {
    return lazy.XmlStream.flat(textOf(this, model));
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
        if (BaseXform.madeIn(this.map).protection === this.parser) {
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
