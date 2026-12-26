// The documents of other programs in a sheet of an .xls, and its ActiveX controls. An .xlsx has the
// data of each in a file, what it is in the sheet, and its picture in VML, that Excel draws. The
// drawing has it once more, and that says what is behind it. Nothing here opens the data.
/* eslint-disable no-bitwise */
const RelType = require('../xlsx/rel-type');
const {element} = require('./xml');
const {propsOf, flagOf, frameOf} = require('./shapes');
const {PICTURE_TYPE, imageData} = require('./vml');

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MICROSOFT = 'http://schemas.microsoft.com/office/2006';
const ACTIVE_X = 'application/vnd.ms-office.activeX';
const START = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

// what `data.flags` says. MS-XLS 2.5.151
const AUTO_PICTURE = 1;
const PRINT_CALC = 4;
const ICON = 8;
const CONTROL = 0x10;
const IN_STREAM = 0x20;
const DEFAULT_SIZE = 0x100;
const AUTO_LOAD = 0x200;
const FORMATS = {2: 'Pict', 9: 'Bitmap'};

// {D7053240-CE69-11CD-A777-00DD01143C57} of its 16 bytes
const classOf = hex => {
  const bytes = hex.match(/../g);
  const back = (from, to) => bytes.slice(from, to).reverse().join('');
  const text = [back(0, 4), back(4, 6), back(6, 8), bytes.slice(8, 10).join(''), bytes.slice(10).join('')].join('-');
  return `{${text.toUpperCase()}}`;
};

// The file of a control, with one more that has its data
const controlPart = ({flags, program, license}, bytes, number) => {
  const xml = element('ax:ocx', {
    'ax:classid': classOf(program),
    'ax:license': license || undefined,
    'ax:persistence': flags & IN_STREAM ? 'persistStreamInit' : 'persistStorage',
    'r:id': 'rId1',
    'xmlns:ax': `${MICROSOFT}/activeX`,
    'xmlns:r': RELATIONSHIPS,
  });
  const part = {name: `xl/activeX/activeX${number}.bin`, contentType: ACTIVE_X, data: bytes, rels: []};
  return {
    name: `xl/activeX/activeX${number}.xml`,
    contentType: `${ACTIVE_X}+xml`,
    data: Buffer.from(START + xml),
    rels: [{Id: 'rId1', Type: `${MICROSOFT}/relationships/activeXControlBinary`, part}],
  };
};

// A picture with something in it as {tag, xml, fallback, rels, vml, vmlRels, vmlType}, and `shape` for
// the drawing. `bytes` is the data and `image` the part of the picture. A document in another file has
// `source` and no data: {link, program, isAutomatic}. The rest is from Controls
const embed = (shape, {box, bytes, source, number, image, macro, looks, anchor, about: aboutOf, frame}) => {
  const {own, id, flags = 17, data} = shape;
  const props = propsOf(shape);
  const isControl = !!(data.flags & CONTROL);
  const name = props.get(896) || `${isControl ? 'Control' : 'Object'} ${id || own}`;
  const isOff = bit => (flags & bit ? undefined : 0);
  const ids = {'r:id': `rIdO${number}`, picture: `rIdP${number}`};
  const about = element(
    isControl ? 'controlPr' : 'objectPr',
    {
      locked: isOff(1),
      defaultSize: data.flags & DEFAULT_SIZE ? undefined : 0,
      print: isOff(16),
      disabled: flags & 0x80 ? 1 : undefined,
      recalcAlways: isControl && data.flags & PRINT_CALC ? 1 : undefined,
      autoFill: isOff(0x2000),
      autoLine: isOff(0x4000),
      autoPict: data.flags & AUTO_PICTURE ? undefined : 0,
      macro: macro || undefined,
      altText: props.get(897) || undefined,
      dde: source ? 1 : undefined,
      linkedCell: data.cell || undefined,
      listFillRange: data.range || undefined,
      'r:id': image ? ids.picture : undefined,
    },
    anchor
  );
  const what = isControl
    ? {shapeId: own, 'r:id': ids['r:id'], name}
    : {
      progId: (source ? source.program : data.class) || undefined,
      dvAspect: data.flags & ICON ? 'DVASPECT_ICON' : undefined,
      link: source && source.link,
      oleUpdate: source && (source.isAutomatic ? 'OLEUPDATE_ALWAYS' : 'OLEUPDATE_ONCALL'),
      autoLoad: data.flags & AUTO_LOAD ? 1 : undefined,
      shapeId: own,
      'r:id': source ? undefined : ids['r:id'],
    };
  const tag = isControl ? 'control' : 'oleObject';
  const partOf = () =>
    isControl
      ? controlPart(data, bytes, number)
      : {
        name: `xl/embeddings/oleObject${number}.bin`,
        contentType: 'application/vnd.openxmlformats-officedocument.oleObject',
        data: bytes,
        rels: [],
      };
  const rels = [];
  if (!source) rels.push({Id: ids['r:id'], Type: `${RELATIONSHIPS}/${isControl ? 'control' : 'oleObject'}`, part: partOf()});
  if (image) rels.push({Id: ids.picture, Type: RelType.Image, part: image});

  const isFilled = flagOf(props, 447, 4);
  const isDrawn = flagOf(props, 511, 3);
  const vml = frame(
    props,
    {type: '#_x0000_t75', filled: isFilled ? 't' : undefined, stroked: isDrawn ? 't' : undefined},
    image && imageData(props, ids.picture, '', value => looks.propertyColor(value)),
    [
      FORMATS[data.format] && `<x:CF>${FORMATS[data.format]}</x:CF>`,
      data.flags & AUTO_PICTURE && '<x:AutoPict/>',
      data.flags & PRINT_CALC && '<x:RecalcAlways/>',
      source && '<x:DDE/>',
      isControl && '<x:MapOCX/>',
    ]
  );
  return {
    tag,
    xml: element(tag, what, about),
    fallback: element(tag, what),
    rels,
    vml: {id: `_x0000_s${own}`, xml: vml},
    vmlRels: image ? [{Id: ids.picture, Type: RelType.Image, part: image}] : [],
    vmlType: PICTURE_TYPE,
    shape: element(
      'xdr:sp',
      {macro: '', textlink: ''},
      element('xdr:nvSpPr', {}, aboutOf(name), element('xdr:cNvSpPr')),
      element(
        'xdr:spPr',
        {bwMode: 'auto'},
        frameOf(box, {}),
        element('a:prstGeom', {prst: 'rect'}, element('a:avLst')),
        isFilled ? looks.fillOf(props).xml : element('a:noFill'),
        isDrawn ? looks.lineOf(props).xml : element('a:ln', {}, element('a:noFill'))
      )
    ),
  };
};

module.exports = {embed};
