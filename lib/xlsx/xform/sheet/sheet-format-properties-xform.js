const _ = require('../../../utils/under-dash');
const {parseBoolean, hide} = require('../../../utils/utils');
const BaseXform = require('../base-xform');

class SheetFormatPropertiesXform extends BaseXform {
  get tag() {
    return 'sheetFormatPr';
  }

  render(xmlStream, model) {
    if (model) {
      const attributes = {
        defaultRowHeight: model.defaultRowHeight,
        outlineLevelRow: model.outlineLevelRow,
        outlineLevelCol: model.outlineLevelCol,
        'x14ac:dyDescent': model.dyDescent,
      };
      // with 0, Excel shows only the columns that have a width
      if (model.defaultColWidth || model.defaultColWidth === 0) {
        attributes.defaultColWidth = model.defaultColWidth;
      }

      // a file without this element, and a sheet that got nothing for it
      if (!_.some(attributes, value => value !== undefined)) return;

      const {defaultRowHeight: height, autoRowHeight} = model;
      // the default is 15, and it is not custom. Nor is the one of a file that does not say so
      if (height === undefined || (!height && height === autoRowHeight)) attributes.defaultRowHeight = 15;
      else if (height !== 15 && height !== autoRowHeight) attributes.customHeight = '1';

      xmlStream.leafNode('sheetFormatPr', attributes);
    }
  }

  parseOpen(node) {
    if (node.name === 'sheetFormatPr') {
      this.model = {
        defaultRowHeight: parseFloat(node.attributes.defaultRowHeight || '0'),
        dyDescent: parseFloat(node.attributes['x14ac:dyDescent'] || '0'),
        outlineLevelRow: parseInt(node.attributes.outlineLevelRow || '0', 10),
        outlineLevelCol: parseInt(node.attributes.outlineLevelCol || '0', 10),
      };
      const {defaultRowHeight} = this.model;
      // the height that is not fixed, as long as it is the default one. See `render`
      if (defaultRowHeight !== 15 && !parseBoolean(node.attributes.customHeight)) {
        hide(this.model, 'autoRowHeight', defaultRowHeight);
      }
      if (node.attributes.defaultColWidth) {
        this.model.defaultColWidth = parseFloat(node.attributes.defaultColWidth);
      }
      return true;
    }
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = SheetFormatPropertiesXform;
