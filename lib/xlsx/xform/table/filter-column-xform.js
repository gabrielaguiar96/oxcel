const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');
const ListXform = require('../list-xform');

const CustomFilterXform = require('./custom-filter-xform');
const NodeXform = require('./node-xform');

// A column has one of these. Only customFilters has a model of its own
const OTHERS = ['filters', 'top10', 'dynamicFilter', 'colorFilter', 'iconFilter'];

const attributesOf = (xmlStream, {colId, filterButton}) =>
  xmlStream.attribute('colId', colId) + (filterButton ? ' hiddenButton="0"' : ' hiddenButton="1"');

class FilterColumnXform extends BaseXform {
  constructor() {
    super();

    this.map = {
      customFilters: new ListXform({
        tag: 'customFilters',
        count: false,
        empty: true,
        childXform: new CustomFilterXform(),
      }),
    };
    this.filterXform = new NodeXform();
    OTHERS.forEach(name => {
      this.map[name] = this.filterXform;
    });
  }

  get tag() {
    return 'filterColumn';
  }

  prepare(model, options) {
    model.colId = options.index.toString();
  }

  render(xmlStream, model) {
    if (model.customFilters || model.filter) {
      xmlStream.openNode(this.tag, attributesOf(xmlStream, model));

      if (model.customFilters) {
        // both of the conditions, or only one of them
        this.map.customFilters.$ = model.customFiltersAnd ? {and: '1'} : undefined;
        this.map.customFilters.render(xmlStream, model.customFilters);
      } else {
        this.filterXform.render(xmlStream, model.filter);
      }

      xmlStream.closeNode();
      return true;
    }
    xmlStream.leafNode(this.tag, attributesOf(xmlStream, model));
    return true;
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    if (this.ignored) {
      this.ignored++;
      return true;
    }
    const {attributes} = node;
    switch (node.name) {
      case this.tag:
        this.ignored = 0;
        this.map.customFilters.reset();
        this.filterXform.reset();
        this.model = {
          filterButton: !utils.parseBoolean(attributes.hiddenButton),
        };
        return true;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          if (node.name === 'customFilters' && utils.parseBoolean(attributes.and)) {
            this.model.customFiltersAnd = true;
          }
          this.parseOpen(node);
        } else {
          this.ignored = 1;
        }
        return true;
    }
  }

  parseText() {}

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    if (this.ignored) {
      this.ignored--;
      return true;
    }
    this.model.customFilters = this.map.customFilters.model || undefined;
    this.model.filter = this.filterXform.model || undefined;
    return false;
  }
}

module.exports = FilterColumnXform;
