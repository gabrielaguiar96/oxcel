// The pictures in the header and footer of a sheet of an .xls. An .xlsx has them in a VML of their own.
// The name of each says its place, and the text of the header has an &G there
/* eslint-disable no-bitwise */
const RelType = require('../xlsx/rel-type');
const {element} = require('./xml');
const {propsOf, flagOf} = require('./shapes');
const {PICTURE_TYPE, imageData} = require('./vml');

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SPACES = {
  'xmlns:v': 'urn:schemas-microsoft-com:vml',
  'xmlns:o': 'urn:schemas-microsoft-com:office:office',
  'xmlns:x': 'urn:schemas-microsoft-com:office:excel',
};
// left, center or right, header or footer, and which pages
const PLACE = /^[LCR][HF](?:FIRST|EVEN)?$/;
// in pixels: more than any paper has
const MOST = 1e5;
const POINTS_PER_PIXEL = 0.75;
// Excel numbers the shapes in groups of so many, and those of the sheets and notes have the first ones
const GROUP = 1024;
const FIRST_GROUP = 1000;

// {element, rel, lost} for the pictures of a sheet, or only `lost` if there are none. `number` is that of
// the sheet, from 1. `mediumOf` gives the medium of a picture, and `partOf` its part
const headerImages = (shapes, number, {mediumOf, partOf, colorOf}) => {
  const group = FIRST_GROUP + number;
  const places = new Set();
  const rels = [];
  const list = [];
  let lost = 0;
  shapes.forEach(shape => {
    const props = propsOf(shape);
    const {anchor = [], shape: [, flags = 0] = []} = shape;
    // the flag is for one that is not there any more
    if (flags & 8) return;
    const place = String(props.get(896) || '').toUpperCase();
    const [width, height] = [0, 2].map(at => anchor[at] | (anchor[at + 1] << 16));
    const isGood = PLACE.test(place) && !places.has(place) && [width, height].every(size => size > 0 && size <= MOST);
    const medium = isGood && mediumOf(props.get(260));
    if (!medium) {
      lost++;
      return;
    }
    places.add(place);
    const Id = `rId${list.length + 1}`;
    rels.push({Id, Type: RelType.Image, part: partOf(medium)});
    const [isFilled, isDrawn] = [flagOf(props, 447, 4), flagOf(props, 511, 3)];
    const style = [
      'position:absolute;margin-left:0;margin-top:0',
      `width:${width * POINTS_PER_PIXEL}pt`,
      `height:${height * POINTS_PER_PIXEL}pt`,
      `z-index:${list.length + 1}`,
    ];
    const color = id => `#${colorOf(props.get(id) || 0).toLowerCase()}`;
    list.push(
      element(
        'v:shape',
        {
          id: place,
          'o:spid': `_x0000_s${(group * GROUP) + list.length + 1}`,
          type: `#${PICTURE_TYPE.id}`,
          alt: props.get(897) || undefined,
          style: style.join(';'),
          filled: isFilled ? 't' : undefined,
          fillcolor: isFilled && props.has(385) ? color(385) : undefined,
          stroked: isDrawn ? 't' : undefined,
          strokecolor: isDrawn ? color(448) : undefined,
          strokeweight: isDrawn && props.get(459) > 0 ? `${props.get(459) / 12700}pt` : undefined,
        },
        imageData(props, Id, props.get(261) || '', colorOf),
        element('o:lock', {'v:ext': 'edit', rotation: 't', aspectratio: flagOf(props, 127, 7) === false ? 'f' : undefined})
      )
    );
  });
  if (!list.length) return {lost};
  const layout = element('o:shapelayout', {'v:ext': 'edit'}, element('o:idmap', {'v:ext': 'edit', data: group}));
  const data = Buffer.from(element('xml', SPACES, layout, PICTURE_TYPE.xml, list));
  const part = {
    name: `xl/drawings/vmlDrawingHF${number}.vml`,
    contentType: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
    data,
    rels,
  };
  const Id = 'rIdHF';
  return {
    element: element('legacyDrawingHF', {'xmlns:r': RELATIONSHIPS, 'r:id': Id}),
    rel: {Id, Type: RelType.VmlDrawing, part},
    lost,
  };
};

module.exports = {headerImages};
