const BaseXform = require('../base-xform');

class WorkbookCalcPropertiesXform extends BaseXform {
  render(xmlStream, model) {
    const {fullCalcOnLoad} = model;
    // the file that was read can say 1, so a `false` is written too
    const no = fullCalcOnLoad === false ? 0 : undefined;
    xmlStream.leafNode('calcPr', {
      calcId: 171027,
      fullCalcOnLoad: fullCalcOnLoad ? 1 : no,
    });
  }

  parseOpen(node) {
    if (node.name === 'calcPr') {
      this.model = {};
      return true;
    }
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = WorkbookCalcPropertiesXform;
