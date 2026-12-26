// The small parts of the XML of a chart, for those that oxcel makes and those of an .xls
const utils = require('../../utils/utils');
const {element} = require('../../xls/xml');

const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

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

module.exports = {DRAWING, RELATIONSHIPS, CHART_TYPE, HEAD, element, c, val, flag, textOf, chartSpace, chartFrame};
