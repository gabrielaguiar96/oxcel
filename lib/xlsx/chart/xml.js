// The small parts of the XML of a chart, for those that oxcel makes and those of an .xls
const utils = require('../../utils/utils');
const {element} = require('../../xls/xml');
const RelType = require('../rel-type');

const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const SHEET_DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const DRAWING_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const SHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const c = (name, ...children) => element(`c:${name}`, {}, ...children);
const val = (name, value) => (value === undefined ? '' : element(`c:${name}`, {val: value}));
const flag = (name, is) => val(name, is ? 1 : 0);
const textOf = (name, text) => `<c:${name}>${utils.xmlEncode(String(text))}</c:${name}>`;

const chartSpace = (...children) =>
  HEAD + element('c:chartSpace', {'xmlns:c': CHART, 'xmlns:a': DRAWING, 'xmlns:r': RELATIONSHIPS}, ...children);

// The box of a chart in a drawing
const chartFrame = (id, name, rel, {descr, hidden, macro = '', frame} = {}) =>
  element(
    'xdr:graphicFrame',
    {macro},
    element(
      'xdr:nvGraphicFramePr',
      {},
      element('xdr:cNvPr', {id, name, descr, hidden: hidden ? 1 : undefined}),
      element('xdr:cNvGraphicFramePr')
    ),
    frame || element('xdr:xfrm', {}, element('a:off', {x: 0, y: 0}), element('a:ext', {cx: 0, cy: 0})),
    element(
      'a:graphic',
      {},
      element(
        'a:graphicData',
        {uri: CHART},
        element('c:chart', {'xmlns:c': CHART, 'xmlns:r': RELATIONSHIPS, 'r:id': rel})
      )
    )
  );

// The parts of a sheet that is only a chart: {name, contentType, data, rels}, as ../preserve-write.js writes
// them. `chart` is the part of the chart. `tabColor`, `protection`, `views` and `page` are elements,
// and `header` is {element, rel} for the pictures of its header
const chartsheetPart = (number, chart, {codeName, tabColor, zoom, protection, views, page, header}, about) => {
  const drawing = element(
    'xdr:wsDr',
    {'xmlns:xdr': SHEET_DRAWING, 'xmlns:a': DRAWING},
    element(
      'xdr:absoluteAnchor',
      {},
      element('xdr:pos', {x: 0, y: 0}),
      // the size of the paper without its margins. Excel measures it again
      element('xdr:ext', {cx: 9294091, cy: 6003636}),
      chartFrame(2, 'Chart 1', 'rId1', about),
      element('xdr:clientData')
    )
  );
  const xml = element(
    'chartsheet',
    {xmlns: MAIN, 'xmlns:r': RELATIONSHIPS},
    element('sheetPr', {codeName}, tabColor),
    element(
      'sheetViews',
      {},
      element('sheetView', {zoomScale: zoom, workbookViewId: 0, zoomToFit: zoom ? undefined : 1})
    ),
    protection,
    views,
    page,
    element('drawing', {'r:id': 'rId1'}),
    header && header.element
  );
  const rel = (Type, part) => [{Id: 'rId1', Type, part}];
  return {
    name: `xl/chartsheets/sheet${number}.xml`,
    contentType: SHEET_TYPE,
    data: Buffer.from(HEAD + xml),
    rels: rel(RelType.Drawing, {
      name: `xl/drawings/chartDrawing${number}.xml`,
      contentType: DRAWING_TYPE,
      data: Buffer.from(HEAD + drawing),
      rels: rel(RelType.Chart, chart),
    }).concat(header ? header.rel : []),
  };
};

module.exports = {
  DRAWING,
  RELATIONSHIPS,
  CHART_TYPE,
  HEAD,
  element,
  c,
  val,
  flag,
  textOf,
  chartSpace,
  chartFrame,
  chartsheetPart,
};
