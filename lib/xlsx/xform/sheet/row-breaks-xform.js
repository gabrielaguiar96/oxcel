'use strict';

const PageBreaksXform = require('./page-breaks-xform');

const ListXform = require('../list-xform');

class RowBreaksXform extends ListXform {
  // the breaks between columns have the same form
  constructor({tag = 'rowBreaks'} = {}) {
    const options = {
      tag,
      count: true,
      childXform: new PageBreaksXform(),
    };
    super(options);
  }

  parseClose(name) {
    const isOpen = super.parseClose(name);
    // a break without a place
    if (!isOpen && this.model) this.model = this.model.filter(({id}) => id);
    return isOpen;
  }

  render(xmlStream, model) {
    if (model && model.length) {
      xmlStream.openNode(this.tag, this.$);
      if (this.count) {
        xmlStream.addAttribute(this.$count, model.length);
        xmlStream.addAttribute('manualBreakCount', model.filter(({man}) => man).length);
      }

      const {childXform} = this;
      model.forEach(childModel => {
        childXform.render(xmlStream, childModel);
      });

      xmlStream.closeNode();
    } else if (this.empty) {
      xmlStream.leafNode(this.tag);
    }
  }
}

module.exports = RowBreaksXform;
