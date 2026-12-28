const BaseXform = require('../base-xform');
const lazy = require('../../../utils/lazy')({
  TextXform: () => require('./text-xform'),
  RichTextXform: () => require('./rich-text-xform'),
  PhoneticTextXform: () => require('./phonetic-text-xform'),
});

// <si>
//   <r></r><r></r>...
// </si>
// <si>
//   <t></t>
// </si>

const Children = BaseXform.lazyMap({
  r: () => new lazy.RichTextXform(),
  t: () => new lazy.TextXform(),
  rPh: () => new lazy.PhoneticTextXform(),
});

class SharedStringXform extends BaseXform {
  constructor(model) {
    super();

    this.model = model;

    this.map = new Children(this);
  }

  get tag() {
    return 'si';
  }

  render(xmlStream, model) {
    xmlStream.openNode(this.tag);
    if (model && model.hasOwnProperty('richText') && model.richText) {
      if (model.richText.length) {
        model.richText.forEach(text => {
          this.map.r.render(xmlStream, text);
        });
      } else {
        this.map.t.render(xmlStream, '');
      }
    } else if (model !== undefined && model !== null) {
      this.map.t.render(xmlStream, model);
    }
    xmlStream.closeNode();
  }

  parseOpen(node) {
    const {name} = node;
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    if (name === this.tag) {
      this.model = {};
      return true;
    }
    this.parser = this.map[name];
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    return false;
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        switch (name) {
          case 'r': {
            // there may be a <t> before
            if (typeof this.model === 'string') {
              this.model = {richText: this.model ? [{text: this.model}] : []};
            }
            let rt = this.model.richText;
            if (!rt) {
              rt = this.model.richText = [];
            }
            rt.push(this.parser.model);
            break;
          }
          case 't':
            this.model = this.parser.model;
            break;
          default:
            break;
        }
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        return false;
      default:
        return true;
    }
  }
}

module.exports = SharedStringXform;
