// What VML says about a picture. Excel still has it for the pictures of documents and headers
const {element} = require('./xml');
const {flagOf} = require('./shapes');

const PICTURE_TYPE = {
  id: '_x0000_t75',
  xml:
    '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" ' +
    'filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/>' +
    '<v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/>' +
    '<v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>' +
    '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/>' +
    '<v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>' +
    '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>',
};

// The old records have the same numbers: parts of 65536
const PARTS = {croptop: 256, cropbottom: 257, cropleft: 258, cropright: 259, gain: 264, blacklevel: 265};
const USUAL = {gain: 65536};

// `relId` is the rel to the image, and `colorOf` gives the color of a property, like FF0000
const imageData = (props, relId, title, colorOf) => {
  const looks = {};
  Object.keys(PARTS).forEach(name => {
    const value = props.get(PARTS[name]);
    if (typeof value === 'number' && value !== (USUAL[name] || 0)) looks[name] = `${value}f`;
  });
  const clear = props.get(263);
  const color = typeof clear === 'number' && clear !== -1 && colorOf(clear);
  return element('v:imagedata', {
    'o:relid': relId,
    'o:title': title,
    ...looks,
    chromakey: color ? `#${color.toLowerCase()}` : undefined,
    grayscale: flagOf(props, 319, 2) ? 't' : undefined,
    bilevel: flagOf(props, 319, 1) ? 't' : undefined,
  });
};

module.exports = {PICTURE_TYPE, imageData};
