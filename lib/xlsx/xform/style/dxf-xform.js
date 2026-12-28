const BaseXform = require('../base-xform');

const BorderXform = require('./border-xform');
const FontXform = require('./font-xform');
const lazy = require('../../../utils/lazy')({
  AlignmentXform: () => require('./alignment-xform'),
  FillXform: () => require('./fill-xform'),
  NumFmtXform: () => require('./numfmt-xform'),
  ProtectionXform: () => require('./protection-xform'),
  Styles: () => require('../../keep/styles'),
});

// these say too what the format takes away
const EXACT = {font: new FontXform(FontXform.EXACT), border: new BorderXform({onlyGiven: true})};

// <xf numFmtId="[numFmtId]" fontId="[fontId]" fillId="[fillId]" borderId="[xf.borderId]" xfId="[xfId]">
//   Optional <alignment>
//   Optional <protection>
// </xf>

// Style assists translation from style model to/from xlsx
class DxfXform extends BaseXform {
  // the extensions of Excel have the same with another name
  constructor(tag = 'dxf') {
    super();
    this.name = tag;

    this.map = {
      alignment: new lazy.AlignmentXform(),
      border: new BorderXform(),
      fill: new lazy.FillXform(),
      font: new FontXform(),
      numFmt: new lazy.NumFmtXform(),
      protection: new lazy.ProtectionXform(),
    };
  }

  get tag() {
    return this.name;
  }

  // how do we generate dxfid?

  render(xmlStream, model) {
    // as it was in the file
    if (model.xml) {
      xmlStream.writeXml(model.xml);
      return;
    }
    const {exact} = lazy.Styles.originOf(model) || {};
    const map = exact || model.isExact ? EXACT : this.map;
    if (exact) model = {...exact, numFmtId: model.numFmtId};
    xmlStream.openNode(this.tag);

    if (model.font) {
      map.font.render(xmlStream, model.font);
    }
    // zero is General, and it takes the format of a cell away
    if (model.numFmt && model.numFmtId !== undefined) {
      const numFmtModel = {id: model.numFmtId, formatCode: model.numFmt.formatCode || model.numFmt};
      this.map.numFmt.render(xmlStream, numFmtModel);
    }
    if (model.fill) {
      this.map.fill.render(xmlStream, model.fill);
    }
    if (model.alignment) {
      this.map.alignment.render(xmlStream, model.alignment);
    }
    if (model.border) {
      map.border.render(xmlStream, model.border);
    }
    if (model.protection) {
      this.map.protection.render(xmlStream, model.protection);
    }

    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }

    switch (node.name) {
      case this.tag:
        // this node is often repeated. Need to reset children, but only those that it had
        if (this._used) {
          this.model = null;
          this._used.forEach(xform => xform.reset());
        } else {
          this.reset();
        }
        this._used = [];
        return true;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          if (this._used) this._used.push(this.parser);
          this.parser.parseOpen(node);
        }
        return true;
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
        this.parser = undefined;
      }
      return true;
    }
    if (name === this.tag) {
      this.model = {
        alignment: this.map.alignment.model,
        border: this.map.border.model,
        fill: this.map.fill.model,
        font: this.map.font.model,
        numFmt: this.map.numFmt.model,
        protection: this.map.protection.model,
      };
      const {font, border} = this.map;
      // ExcelJS writes all the sides of a border, and nothing about a font that is not bold
      if ((font.model && font.off) || (border.model && border.empty)) {
        const exact = {...this.model, isExact: true};
        if (font.model) exact.font = {...font.model, ...font.off};
        if (border.model) exact.border = {...border.empty, ...border.model};
        lazy.Styles.setOrigin(this.model, {exact});
      }
      return false;
    }

    return true;
  }
}

module.exports = DxfXform;
