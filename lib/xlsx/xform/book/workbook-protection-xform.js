const BaseXform = require('../base-xform');

// The lock of the structure of a workbook. It is only kept, as it is in the file
class WorkbookProtectionXform extends BaseXform {
  get tag() {
    return 'workbookProtection';
  }

  render(xmlStream, model) {
    if (model) xmlStream.leafNode(this.tag, model);
  }

  parseOpen({name, attributes}) {
    if (name !== this.tag) return false;
    const names = Object.keys(attributes).filter(key => !key.includes(':'));
    if (names.length) {
      this.model = {};
      names.forEach(key => {
        this.model[key] = attributes[key];
      });
    }
    return true;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = WorkbookProtectionXform;
