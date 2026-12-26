const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

const SPACES = {9: '\t', a: '\n', d: '\r'};
const FORMULAS = ['calculatedColumnFormula', 'totalsRowFormula'];

class TableColumnXform extends BaseXform {
  get tag() {
    return 'tableColumn';
  }

  prepare(model, options) {
    model.id = options.index + 1;
  }

  render(xmlStream, model) {
    xmlStream.openNode(this.tag, {
      id: model.id.toString(),
      // a line of a cell ends with \n in the file, and the name must be the text of the cell
      name: model.name && model.name.toString().replace(/\r\n?/g, '\n'),
      totalsRowLabel: model.totalsRowLabel,
      totalsRowFunction: model.totalsRowFunction,
      dataDxfId: model.dxfId,
    });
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
        // Excel writes a line break as _x000a_
        name: attributes.name && attributes.name.replace(/_x000([9ad])_/gi, (_, digit) => SPACES[digit.toLowerCase()]),
        totalsRowLabel: attributes.totalsRowLabel,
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
