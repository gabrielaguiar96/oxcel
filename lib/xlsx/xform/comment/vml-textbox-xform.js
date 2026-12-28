const BaseXform = require('../base-xform');

// how many centimeters a unit has. A number without one was always taken for millimeters here
const UNITS = {mm: 0.1, cm: 1, in: 2.54, pt: 2.54 / 72, pc: 2.54 / 6, px: 2.54 / 96};
const NUMBER = /^\s{0,9}([-+]?(?:\d{1,9}(?:\.\d{0,20})?|\.\d{1,20}))\s{0,9}([a-z]{2})?\s{0,9}$/i;

// left, top, right and bottom: for a new note, and those of the format for a file that has only some
const USUAL = [0.13, 0.13, 0.25, 0.25];
const OF_FORMAT = [0.254, 0.127, 0.254, 0.127];

const round = number => Math.round(number * 1e4) / 1e4;

const readInset = (text = '') => {
  const margins = text.split(',', 4).map(margin => {
    const [, number, unit = 'mm'] = NUMBER.exec(margin) || [];
    const centimeters = number * UNITS[unit.toLowerCase()];
    return Number.isNaN(centimeters) ? undefined : round(centimeters);
  });
  if (margins.every(margin => margin === undefined)) return undefined;
  return OF_FORMAT.map((usual, i) => (margins[i] === undefined ? usual : margins[i]));
};

const insetToXml = inset =>
  USUAL.map((usual, i) => {
    const margin = parseFloat(inset[i]);
    return `${round((Number.isFinite(margin) ? margin : usual) * 10)}mm`;
  }).join(',');

const textboxOf = inset =>
  `<v:textbox style="mso-direction-alt:auto"${inset}><div style="text-align:left"/></v:textbox>`;
// of most notes
const USUAL_TEXTBOX = textboxOf(` inset="${insetToXml(USUAL)}"`);
const isUsual = inset => USUAL.every((usual, i) => inset[i] === usual);

class VmlTextboxXform extends BaseXform {
  get tag() {
    return 'v:textbox';
  }

  render(xmlStream, model) {
    let inset;
    if (model && model.note) {
      ({inset} = model.note.margins || {});
      if (Array.isArray(inset)) {
        if (isUsual(inset)) {
          xmlStream.writeXml(USUAL_TEXTBOX);
          return;
        }
        inset = insetToXml(inset);
      }
    }
    xmlStream.writeXml(textboxOf(xmlStream.attribute('inset', inset || undefined)));
  }

  parseOpen(node) {
    switch (node.name) {
      case this.tag:
        this.model = {inset: readInset(node.attributes.inset)};
        return true;
      default:
        return true;
    }
  }

  parseText() {}

  parseClose(name) {
    switch (name) {
      case this.tag:
        return false;
      default:
        return true;
    }
  }
}

module.exports = VmlTextboxXform;
