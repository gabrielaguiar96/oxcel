const BaseXform = require('../base-xform');

const lazy = require('../../../utils/lazy')({
  XmlStream: () => require('../../../utils/xml-stream'),
  ListXform: () => require('../list-xform'),
  AutoFilterXform: () => require('./auto-filter-xform'),
  TableColumnXform: () => require('./table-column-xform'),
  TableStyleInfoXform: () => require('./table-style-info-xform'),
});

// as a text. A workbook can have many tables
let rootAttributes;

class TableXform extends BaseXform {
  constructor() {
    super();

    this.map = {
      autoFilter: new lazy.AutoFilterXform(),
      tableColumns: new lazy.ListXform({
        tag: 'tableColumns',
        count: true,
        empty: true,
        childXform: new lazy.TableColumnXform(),
      }),
      tableStyleInfo: new lazy.TableStyleInfoXform(),
    };
  }

  prepare(model, options) {
    this.map.autoFilter.prepare(model);
    this.map.tableColumns.prepare(model.columns, options);
  }

  get tag() {
    return 'table';
  }

  // each element makes its own model, and the ones that a table does not have must not be those of the last one
  reset() {
    const {autoFilter, tableColumns, tableStyleInfo} = this.map;
    this.model = null;
    autoFilter.model = null;
    tableColumns.model = null;
    tableStyleInfo.model = null;
  }

  render(xmlStream, model) {
    const {id, name, displayName, tableRef, totalsRow, headerRow} = model;
    const names = model.fileNames || {name, displayName: displayName || name};
    xmlStream.openXml(lazy.XmlStream.StdDocAttributes);
    if (!rootAttributes) rootAttributes = lazy.XmlStream.toText(TableXform.TABLE_ATTRIBUTES);
    // a new object with all of them takes longer
    xmlStream.openNode(this.tag, rootAttributes);
    xmlStream.addAttribute('id', id);
    xmlStream.addAttribute('name', names.name);
    xmlStream.addAttribute('displayName', names.displayName);
    xmlStream.addAttribute('ref', tableRef);
    xmlStream.addAttribute(totalsRow ? 'totalsRowCount' : 'totalsRowShown', '1');
    xmlStream.addAttribute('headerRowCount', headerRow ? '1' : '0');

    // Excel repairs a file with a filter and no header
    if (model.headerRow && model.autoFilterRef) {
      this.map.autoFilter.render(xmlStream, model);
    }
    this.map.tableColumns.render(xmlStream, model.columns);
    if (model.style) {
      this.map.tableStyleInfo.render(xmlStream, model.style);
    }

    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    const {name, attributes} = node;
    switch (name) {
      case this.tag:
        this.reset();
        this.model = {
          name: attributes.name,
          displayName: attributes.displayName || attributes.name,
          tableRef: attributes.ref,
          totalsRow: parseInt(attributes.totalsRowCount || 0, 10) > 0,
          // there is a header if the file does not say so
          headerRow: attributes.headerRowCount !== '0',
        };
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
        this.model.columns = this.map.tableColumns.model || [];
        if (this.map.autoFilter.model) {
          this.model.autoFilterRef = this.map.autoFilter.model.autoFilterRef;
          // the file has only the columns that are not like this
          this.model.columns.forEach(column => {
            column.filterButton = true;
          });
          this.map.autoFilter.model.columns.forEach((filter, index) => {
            const column = this.model.columns[this.map.autoFilter.colIds[index]];
            if (column) Object.assign(column, filter);
          });
        }
        this.model.style = this.map.tableStyleInfo.model || undefined;
        return false;
      default:
        // could be some unrecognised tags
        return true;
    }
  }

  reconcile(model, options) {
    // fetch the dfxs from styles
    model.columns.forEach(column => {
      // the number is for the styles of this file only
      const styleOf = id => (options.styles && options.styles.getDxfStyle(id)) || undefined;
      if (column.dxfId !== undefined) {
        const style = styleOf(column.dxfId);
        // as the style of a cell
        if (style) column.style = {...style, numFmt: style.numFmt && style.numFmt.formatCode};
        delete column.dxfId;
      }
      const {filter} = column;
      if (filter && filter.attributes.dxfId !== undefined) {
        filter.style = styleOf(filter.attributes.dxfId);
        if (!filter.style) delete column.filter;
      }
    });
  }
}

TableXform.TABLE_ATTRIBUTES = {
  xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  'mc:Ignorable': 'xr xr3',
  'xmlns:xr': 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
  'xmlns:xr3': 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3',
  // 'xr:uid': '{00000000-000C-0000-FFFF-FFFF00000000}',
};

module.exports = TableXform;
