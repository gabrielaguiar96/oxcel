// What the user drew in a chart of an .xls. An .xlsx has it in a part of its own, with the same
// elements as the drawing of a sheet. Only their places are not: they are parts of the size of the chart
/* eslint-disable no-bitwise */
const {Drawing, COMMENT} = require('./drawing');
const {clamp} = require('./chart-looks');
const {element} = require('./xml');

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/';
const CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml';

// An .xls counts the places in these parts of the chart without its border, that has 4 points at each
// side. So Excel 2007 has 0.936 for 3793 in a chart of 292 points, and 0.98715 for 4003
const PARTS = 4000;
const BORDER = 4 * 12700;
// if a shape is out of its chart by more than this part of it, it is not at the same place
const NEAR = 0.01;
const DIGITS = 1e5;
// The size of a chart if the file does not say it, or if it is in hidden cells and has almost none
const LEAST = 360000;
const USUAL = {cx: 5486400, cy: 3200400};

class ChartDrawing extends Drawing {
  // `size` is that of the chart in EMU, and `sheetName` the sheet that it is in, if that has cells.
  // The others are as in a sheet
  constructor({size, sheetName, ...others}) {
    super(others);
    this.sheetName = sheetName;
    this.size = size.cx >= LEAST && size.cy >= LEAST ? size : USUAL;
  }

  add(shape) {
    const {kind, flags, anchor = [], old} = shape;
    if (flags & 0x100 || kind === COMMENT) return;
    if (anchor.length !== 9) {
      this.lose('shapes');
      return;
    }
    const {ends, box, from: [left, top], to: [right, bottom]} = this.placeOf(anchor, old);
    const xml = this.node(shape, box, []);
    if (!xml) return;
    if (ends.some(end => end < -NEAR || end > 1 + NEAR)) this.lose('shapeParts');
    const corner = (tag, x, y) => element(tag, {}, `<xdr:x>${x}</xdr:x><xdr:y>${y}</xdr:y>`);
    const from = corner('xdr:from', left, top);
    // it does not grow with the chart
    const isFixed = !old && anchor[0] & 2;
    this.anchors.push(
      isFixed
        ? element('xdr:absSizeAnchor', {}, from, element('xdr:ext', {cx: Math.round(box.cx), cy: Math.round(box.cy)}), xml)
        : element('xdr:relSizeAnchor', {}, from, corner('xdr:to', right, bottom), xml)
    );
  }

  // a picture in a chart cannot show cells
  cellsIn() {
    return undefined;
  }

  placeOf(anchor, isOld) {
    const {cx, cy} = this.size;
    const ends = [1, 3, 5, 7].map((at, i) => {
      const size = i % 2 ? cy : cx;
      // each one is two numbers of 16 bits. In Excel 5.0 it is only the second one
      const place = isOld ? (anchor[at + 1] << 16) >> 16 : anchor[at] | (anchor[at + 1] << 16);
      const inside = size - BORDER - BORDER;
      return (BORDER + ((place / PARTS) * inside)) / size;
    });
    const [x1, y1, x2, y2] = ends.map(end => Math.round(clamp(end, 0, 1) * DIGITS) / DIGITS);
    const from = [Math.min(x1, x2), Math.min(y1, y2)];
    const to = [Math.max(x1, x2), Math.max(y1, y2)];
    const box = {x: from[0] * cx, y: from[1] * cy, cx: (to[0] - from[0]) * cx, cy: (to[1] - from[1]) * cy};
    return {ends, from, to, box};
  }

  boxOf({cells}) {
    return this.placeOf(cells, true).box;
  }

  node(shape, ...more) {
    const xml = super.node(shape, ...more);
    // an .xlsx cannot say there that a shape is not locked, or that it is not on paper
    if (xml && shape.flags !== undefined && (shape.flags & 17) !== 17) this.lose('shapeLocks');
    return xml;
  }

  // a cell must say its sheet there
  shape(shape, ...more) {
    const {link} = shape;
    if (!link || link.includes('!')) return super.shape(shape, ...more);
    const own = this.sheetName === undefined ? null : `'${this.sheetName.replace(/'/g, '\'\'')}'!${link}`;
    return super.shape({...shape, link: own}, ...more);
  }

  // an .xlsx has no buttons and lists there, and no chart in a chart
  control() {
    this.lose('formControls');
  }

  chart() {
    this.lose('charts');
  }

  // as preserve-write.js takes it, or undefined if there is nothing in it
  get part() {
    if (!this.anchors.length) return undefined;
    // an `<` of a text is not one here
    const inside = this.anchors.join('').replace(/<(\/?)xdr:/g, '<$1cdr:');
    const names = {'xmlns:c': `${DRAWING}chart`, 'xmlns:cdr': `${DRAWING}chartDrawing`, 'xmlns:a': `${DRAWING}main`};
    const data = Buffer.from(HEAD + element('c:userShapes', names, inside));
    return {name: 'xl/drawings/chartShapes1.xml', contentType: CONTENT_TYPE, data, rels: this.rels};
  }
}

module.exports = ChartDrawing;
