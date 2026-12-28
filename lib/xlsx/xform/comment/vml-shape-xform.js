const BaseXform = require('../base-xform');
const VmlTextboxXform = require('./vml-textbox-xform');
const VmlClientDataXform = require('./vml-client-data-xform');

const DEFAULT_SIZE = 'width:97.8pt;height:59.1pt';

// A sheet can have thousands of notes, and most of this is the same in all of them
const styleOf = (size, isVisible) =>
  `position:absolute; margin-left:105.3pt;margin-top:10.5pt;${
    size ? `width:${size.width * 0.75}pt;height:${size.height * 0.75}pt` : DEFAULT_SIZE
  };z-index:1;visibility:${isVisible ? 'visible' : 'hidden'}`;
const HIDDEN = ` style="${styleOf(undefined, false)}"`;
const COLORS = ' fillcolor="infoBackground [80]" strokecolor="none [81]"';
const LOOK =
  '<v:fill color2="infoBackground [80]"/><v:shadow color="none [81]" obscured="t"/><v:path o:connecttype="none"/>';

// how many pixels a unit has
const UNITS = {px: 1, pt: 96 / 72, in: 96, cm: 96 / 2.54, mm: 96 / 25.4};

// the size of a note in pixels, or undefined if it is the one that a note gets here
const sizeOf = (style = '') => {
  if (style.includes(DEFAULT_SIZE)) return undefined;
  const [width, height] = ['width', 'height'].map(name => {
    const find = new RegExp(`(?:^|;)\\s{0,9}${name}:\\s{0,9}([\\d.]{1,20})(px|pt|in|cm|mm)`);
    const [, number, unit] = find.exec(style) || [];
    return Math.round(number * UNITS[unit]);
  });
  return width > 0 && height > 0 && width <= 1e5 && height <= 1e5 ? {width, height} : undefined;
};

class VmlShapeXform extends BaseXform {
  constructor() {
    super();
    this.map = {
      'v:textbox': new VmlTextboxXform(),
      'x:ClientData': new VmlClientDataXform(),
    };
  }

  get tag() {
    return 'v:shape';
  }

  render(xmlStream, model, index) {
    const {
      size,
      note: {visible, margins},
    } = model;
    const style = size || visible ? xmlStream.attribute('style', styleOf(size, visible)) : HIDDEN;
    const mode = xmlStream.attribute('o:insetmode', margins && margins.insetmode);
    xmlStream.openNode('v:shape', ` id="_x0000_s${1025 + index}" type="#_x0000_t202"${style}${COLORS}${mode}`);
    xmlStream.writeXml(LOOK);
    this.map['v:textbox'].render(xmlStream, model);
    this.map['x:ClientData'].render(xmlStream, model);

    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }

    switch (node.name) {
      case this.tag:
        this.reset();
        this.model = {
          margins: {
            insetmode: node.attributes['o:insetmode'],
          },
          anchor: '',
          editAs: '',
          protection: {},
        };
        this.size = sizeOf(node.attributes.style);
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

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        // these two are for the sheet, that takes them out
        this.model.isNote = !!this.map['x:ClientData'].model && this.map['x:ClientData'].model.isNote;
        this.model.cell = this.map['x:ClientData'].model && this.map['x:ClientData'].model.cell;
        if (this.size) this.model.size = this.size;
        if (this.map['x:ClientData'].model && this.map['x:ClientData'].model.visible) this.model.visible = true;
        this.model.margins.inset = this.map['v:textbox'].model && this.map['v:textbox'].model.inset;
        this.model.protection =
          this.map['x:ClientData'].model && this.map['x:ClientData'].model.protection;
        this.model.anchor = this.map['x:ClientData'].model && this.map['x:ClientData'].model.anchor;
        this.model.editAs = this.map['x:ClientData'].model && this.map['x:ClientData'].model.editAs;
        return false;
      default:
        return true;
    }
  }
}

module.exports = VmlShapeXform;
