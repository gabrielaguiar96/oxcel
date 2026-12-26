// The charts of a streaming writer. A row that is written is gone, so the values that a chart keeps of its
// cells are taken while the rows go by. The parts of the charts are written after all the sheets.
const DrawingXform = require('../../xlsx/xform/drawing/drawing-xform');
const RelationshipsXform = require('../../xlsx/xform/core/relationships-xform');
const RelType = require('../../xlsx/rel-type');
const {ChartParts, anchorOf} = require('../../xlsx/chart/parts');
const {CellValues} = require('../../xlsx/chart/cell-values');
const {fail} = require('../../doc/chart-options');
const {textOfArea} = require('../../doc/chart-reference');
const {SheetSizes} = require('../../utils/sheet-sizes');

const keyOf = (area, withHidden) => `${textOfArea(area)}${withHidden ? ' with hidden' : ''}`;

class ChartsWriter {
  constructor(workbook) {
    this.workbook = workbook;
    // [{reference, withHidden}] about sheets that are not there yet
    this._waiting = [];
    this.drawings = [];
    this.charts = [];
  }

  // From now on, the rows that the chart is about leave their values
  watch(chart) {
    const withHidden = !!chart.options.showHiddenCells;
    chart.eachReference(reference => {
      const {table} = reference;
      if (table) fail('', `uses '${table}', and a workbook that is written as a stream has no tables`);
      this._waiting.push({reference, withHidden});
    });
    this.settle();
  }

  // to call when there is a new sheet
  settle() {
    const date1904 = this.workbook._date1904;
    this._waiting = this._waiting.filter(({reference, withHidden}) => {
      reference.settle();
      const {sheet, area} = reference;
      if (!sheet) return true;
      const areas = sheet._chartAreas || (sheet._chartAreas = new Map());
      const key = keyOf(area, withHidden);
      // when a row of them is already written, its values are not known
      const isLate = sheet.committed || sheet._rowZero > area.top;
      if (!isLate && !areas.has(key)) areas.set(key, new CellValues(area, {date1904, withHidden}));
      return false;
    });
  }

  // `worksheet` writes its last bytes, and its charts are these
  addDrawing(worksheet) {
    const name = `drawing${worksheet.id}`;
    const drawing = {name, worksheet, charts: worksheet.getCharts(), sizes: new SheetSizes(worksheet)};
    // the place of a chart may need the rows, and they go now
    drawing.ranges = drawing.charts.map(chart => anchorOf(chart.model, undefined, drawing.sizes).range);
    this.drawings.push(drawing);
    return `../drawings/${name}.xml`;
  }

  write(zip) {
    const parts = new ChartParts({
      workbook: this.workbook,
      date1904: this.workbook._date1904,
      tablesOf: () => [],
      read: (sheet, area, {withHidden}) => {
        const values = sheet._chartAreas && sheet._chartAreas.get(keyOf(area, withHidden));
        return values && values.finish(values.next - 1, sheet.columns);
      },
    });
    const xform = new DrawingXform();
    const relsXform = new RelationshipsXform();
    this.drawings.sort((a, b) => a.worksheet.id - b.worksheet.id);
    this.drawings.forEach(({name, worksheet, charts, ranges}) => {
      const rels = [];
      const anchors = charts.map((chart, i) => {
        const Id = `rId${i + 1}`;
        const {options} = chart;
        rels.push({Id, Type: RelType.Chart, Target: `../charts/${parts.add(options, worksheet)}`});
        return anchorOf({options, range: ranges[i]}, Id);
      });
      const drawing = {anchors};
      xform.prepare(drawing, {});
      zip.append(xform.toXml(drawing), {name: `xl/drawings/${name}.xml`});
      zip.append(relsXform.toXml(rels), {name: `xl/drawings/_rels/${name}.xml.rels`});
    });
    this.charts = parts.list;
    this.charts.forEach(({name, xml}) => zip.append(xml, {name: `xl/charts/${name}`}));
  }
}

module.exports = ChartsWriter;
