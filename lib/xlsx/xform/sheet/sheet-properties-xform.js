const BaseXform = require('../base-xform');
const ColorXform = require('../style/color-xform');
const PageSetupPropertiesXform = require('./page-setup-properties-xform');
const OutlinePropertiesXform = require('./outline-properties-xform');

const Children = BaseXform.lazyMap({
  tabColor: () => new ColorXform('tabColor'),
  pageSetUpPr: () => new PageSetupPropertiesXform(),
  outlinePr: () => new OutlinePropertiesXform(),
});

class SheetPropertiesXform extends BaseXform {
  constructor() {
    super();

    this.map = new Children(this);
  }

  get tag() {
    return 'sheetPr';
  }

  render(xmlStream, model) {
    if (model) {
      xmlStream.addRollback();
      xmlStream.openNode('sheetPr', {codeName: model.codeName});

      let inner = !!model.codeName;
      inner = this.map.tabColor.render(xmlStream, model.tabColor) || inner;
      // the format fixes this order. Excel refuses a file with another one
      inner = this.map.outlinePr.render(xmlStream, model.outlineProperties) || inner;
      inner = this.map.pageSetUpPr.render(xmlStream, model.pageSetup) || inner;

      if (inner) {
        xmlStream.closeNode();
        xmlStream.commit();
      } else {
        xmlStream.rollback();
      }
    }
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    if (node.name === this.tag) {
      this.reset();
      this.codeName = node.attributes.codeName;
      return true;
    }
    if (this.map[node.name]) {
      this.parser = this.map[node.name];
      this.parser.parseOpen(node);
      return true;
    }
    return false;
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
      return true;
    }
    return false;
  }

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    if (this.map.tabColor.model || this.map.pageSetUpPr.model || this.map.outlinePr.model) {
      this.model = {};
      if (this.map.tabColor.model) {
        this.model.tabColor = this.map.tabColor.model;
      }
      if (this.map.pageSetUpPr.model) {
        this.model.pageSetup = this.map.pageSetUpPr.model;
      }
      if (this.map.outlinePr.model) {
        this.model.outlineProperties = this.map.outlinePr.model;
      }
    } else {
      this.model = null;
    }
    return false;
  }
}

module.exports = SheetPropertiesXform;
