// Makes the parts of the charts of a file, for the writer and for the streaming writer
const ChartReference = require('../../doc/chart-reference');
const lazy = require('../../utils/lazy')({
  ChartOptions: () => require('../../doc/chart-options'),
  colCache: () => require('../../utils/col-cache'),
  ChartXml: () => require('./chart-xml'),
  Xml: () => require('./xml'),
  ColorXform: () => require('../xform/style/color-xform'),
  SheetSizes: () => require('../../utils/sheet-sizes'),
});

const {LOST, quote, textOfArea} = ChartReference;

// The cells of a table: {header, top, bottom, left, right, columns}. `top` and `bottom` are those of the values
const areaOfTable = ({tableRef, headerRow, totalsRow, columns}) => {
  const {top, left, bottom, right} = lazy.colCache.decode(tableRef.includes(':') ? tableRef : `${tableRef}:${tableRef}`);
  return {
    header: headerRow ? top : undefined,
    top: top + (headerRow ? 1 : 0),
    bottom: bottom - (totalsRow ? 1 : 0),
    left,
    right,
    columns,
  };
};

// The anchor of a chart in a drawing, for DrawingXform
const anchorOf = ({options: {name, altText}, range}, rId, sizes = new lazy.SheetSizes.SheetSizes()) => ({
  chart: {rId, name, descr: altText},
  range: lazy.SheetSizes.placeOf(range, sizes),
});

class ChartParts {
  // `tablesOf()` gives [{worksheet, table}] with the models of the tables, and `read(worksheet, area, options)`
  // the CellValues of an area, or undefined if nobody knows them
  constructor({workbook, date1904, tablesOf, read}) {
    this.workbook = workbook;
    this.date1904 = !!date1904;
    this.tablesOf = tablesOf;
    this.read = read;
    // [{name, xml}]
    this.list = [];
  }

  // Makes the part of a chart, from its options as in the model, and gives its name without the folder.
  // `sheet` is {id, name}
  add(options, sheet) {
    const name = `chart${this.list.length + 1}.xml`;
    this.list.push({name, xml: this._xmlOf(options, sheet)});
    return name;
  }

  // Makes the parts of the chart sheets, in the empty `part` that each has
  fillSheets(sheets) {
    const tabOf = ({tabColor}) => tabColor && new lazy.ColorXform('tabColor').toXml(tabColor);
    sheets.forEach(({name, chart, properties = {}, part}, i) => {
      const own = {
        name: `xl/charts/chart${i + 1}.xml`,
        contentType: lazy.Xml.CHART_TYPE,
        data: this._xmlOf(chart, {name}),
      };
      const about = {descr: chart.altText};
      Object.assign(part, lazy.Xml.chartsheetPart(i + 1, own, {tabColor: tabOf(properties)}, about), {isNew: true});
      own.isNew = true;
      part.rels[0].part.isNew = true;
    });
  }

  _xmlOf(given, {id, name}) {
    const {workbook, date1904} = this;
    const worksheet = id === undefined ? undefined : workbook.getWorksheet(id);
    const about = `${given.name ? `the chart '${given.name}'` : 'a chart'} of the sheet '${name}'`;
    const options = lazy.ChartOptions.normalize(given, {worksheet, workbook});
    const {data, showHiddenCells} = options;
    if (data) this._addTable(options, about);
    options.series.forEach(series => this._nameByTable(series, about));

    // the same cells are often there more than once
    const known = new Map();
    const resolved = lazy.ChartOptions.mapReferences(options, reference => {
      const {sheet, area} = this._placeOf(reference, about);
      if (!sheet) return {formula: LOST};
      const formula = `${quote(sheet.name)}!${textOfArea(area, '$')}`;
      if (!known.has(formula)) {
        const cells = this.read(sheet, area, {date1904, withHidden: !!showHiddenCells});
        known.set(formula, {formula, cells: cells && cells.isWhole ? cells : undefined});
      }
      return known.get(formula);
    });
    return new lazy.ChartXml.ChartXml(resolved, {date1904}).xml;
  }

  _table(name, about) {
    const key = name.toLowerCase();
    const found = this.tablesOf().find(({table}) =>
      [table.name, table.displayName].some(own => own && String(own).toLowerCase() === key)
    );
    if (!found) lazy.ChartOptions.fail('', `${about} uses '${name}', and the workbook has no table with this name`);
    return {worksheet: found.worksheet, ...areaOfTable(found.table)};
  }

  _columnOf(table, {table: name, column}, about) {
    const index = table.columns.findIndex(own => String(own.name).toLowerCase() === column.toLowerCase());
    if (index < 0) lazy.ChartOptions.fail('', `${about} uses '${name}[${column}]', and the table has no such column`);
    return table.left + index;
  }

  // {sheet, area}, without a sheet if it is gone
  _placeOf(reference, about) {
    if (reference.table) {
      const table = this._table(reference.table, about);
      const {top, bottom} = table;
      const left = this._columnOf(table, reference, about);
      return {sheet: table.worksheet, area: {top, left, bottom, right: left}};
    }
    if (reference.isGone) return {};
    const {sheet, sheetName, area} = reference;
    if (!sheet) lazy.ChartOptions.fail('', `${about} uses the sheet '${sheetName}', and the workbook has no such sheet`);
    return {sheet, area};
  }

  // a chart about a whole table
  _addTable(options, about) {
    const {header, top, bottom, left, right, columns, worksheet} = this._table(options.data.table, about);
    const makeReference = area => Object.assign(options.data.withArea(area), {table: undefined, sheet: worksheet});
    const range = makeReference({top: header || top - 1, left, bottom, right});
    const found = lazy.ChartOptions.seriesOfRange(range, 'columns', 'data', options.type === 'bubble').map(series => {
      if (header) return series;
      return {...series, name: String(columns[series.values.area.left - left].name)};
    });
    options.series = lazy.ChartOptions.addToSeries(found, options.series);
    lazy.ChartOptions.checkAll(lazy.ChartOptions.usedBy(options), text => lazy.ChartOptions.fail('', `${about} is about a table, and its series ${text}`));
    delete options.data;
  }

  // the name of a series is that of the column of its table
  _nameByTable(series, about) {
    const {name, values} = series;
    if (name !== undefined || !values.table) return;
    const table = this._table(values.table, about);
    const left = this._columnOf(table, values, about);
    const {header, worksheet: sheet} = table;
    series.name = values.column;
    if (!header) return;
    const area = {top: header, left, bottom: header, right: left};
    series.name = {formula: Object.assign(values.withArea(area), {table: undefined, sheet})};
  }
}

module.exports = {ChartParts, anchorOf};
