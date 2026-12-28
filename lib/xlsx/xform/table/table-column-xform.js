const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

const FORMULAS = ['calculatedColumnFormula', 'totalsRowFormula'];

// Excel writes a line break as _x000a_, and a text that looks like that with a code for its first character
const decode = text => text && text.replace(/_x([0-9a-f]{4})_/gi, (_, code) => String.fromCharCode(parseInt(code, 16)));

class TableColumnXform extends BaseXform {
  get tag() {
    return 'tableColumn';
  }

  prepare(model, options) {
    model.id = options.index + 1;
  }

  render(xmlStream, model) {
    const {totalsRowLabel: label} = model;
    // a line of a cell ends with \n in the file, and the name must be the text of the cell
    const name = model.name && utils.escapeCodes(model.name.toString().replace(/\r\n?/g, '\n'));
    xmlStream.openNode(
      this.tag,
      xmlStream.attribute('id', model.id) +
        xmlStream.attribute('name', name) +
        xmlStream.attribute('totalsRowLabel', label && utils.escapeCodes(label.toString())) +
        xmlStream.attribute('totalsRowFunction', model.totalsRowFunction) +
        xmlStream.attribute('dataDxfId', model.dxfId)
    );
    if (model.calculatedColumnFormula) {
      const attributes = model.calculatedColumnArray ? {array: '1'} : undefined;
      xmlStream.leafNode('calculatedColumnFormula', attributes, model.calculatedColumnFormula);
    }
    if (model.totalsRowFunction === 'custom' && model.totalsRowFormula) {
      const attributes = model.totalsRowArray ? {array: '1'} : undefined;
      xmlStream.leafNode('totalsRowFormula', attributes, model.totalsRowFormula);
    }
    xmlStream.closeNode();
    return true;
  }

  parseOpen(node) {
    if (node.name === this.tag) {
      const {attributes} = node;
      this.model = {
        name: decode(attributes.name),
        totalsRowLabel: decode(attributes.totalsRowLabel),
        totalsRowFunction: attributes.totalsRowFunction,
        // dxfId is in the files of ExcelJS, but not in the format
        dxfId: attributes.dataDxfId || attributes.dxfId,
      };
      return true;
    }
    if (FORMULAS.includes(node.name)) {
      this.text = [];
      if (utils.parseBoolean(node.attributes.array)) {
        this.model[node.name === FORMULAS[0] ? 'calculatedColumnArray' : 'totalsRowArray'] = true;
      }
    }
    return false;
  }

  parseText(text) {
    if (this.text) {
      this.text.push(text);
    }
  }

  parseClose(name) {
    if (this.text && FORMULAS.includes(name)) {
      this.model[name] = this.text.join('');
      this.text = undefined;
    }
    return name !== this.tag;
  }
}

module.exports = TableColumnXform;
