// The pictures and comments of an .xls, from the shapes that the engine reads.
//
// A picture that is only a picture goes to the media of its sheet. One that is cut, turned or has
// something else that ExcelJS does not model is there too, but the file gets it as `preserved`, as
// if it came from an .xlsx. See ../xlsx/preserve-read.js
/* eslint-disable no-bitwise */
const RelType = require('../xlsx/rel-type');
const {isSize} = require('../xlsx/note-place');
const {clamp} = require('./grid');
const {element} = require('./xml');
const {chartFrame} = require('./chart');

// a color or a size of the format is a number with 16 bits after the point
const ONE = 65536;

const CHART = 5;
const PICTURE = 8;
// the properties of a shape, by their number in MS-ODRAW
const propsOf = ({props}) => new Map(props);

// 16 yes or no in one number, and which of them the shape says
const flagOf = (props, id, bit) => {
  const flags = props.get(id) || 0;
  return flags & (ONE << bit) ? (flags & (1 << bit)) !== 0 : undefined;
};

const DASHES = [undefined, 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot'];

const colorOf = (value, styles) => {
  if (value & 0x8000000) {
    const {argb} = styles.color(value & 0xff) || {};
    return argb && argb.slice(2);
  }
  // of the system or of another color
  if (value & 0x10000000) return undefined;
  return [value, value >> 8, value >> 16].map(byte => (byte & 255).toString(16).padStart(2, '0')).join('').toUpperCase();
};

const lineOf = (props, styles) => {
  if (!flagOf(props, 511, 3)) return undefined;
  const color = colorOf(props.get(448) || 0, styles) || '000000';
  return element(
    'a:ln',
    {w: props.get(459) === undefined ? 9525 : clamp(props.get(459), 20116800)},
    element('a:solidFill', {}, element('a:srgbClr', {val: color})),
    DASHES[props.get(462)] && element('a:prstDash', {val: DASHES[props.get(462)]})
  );
};

// what a picture has and ExcelJS does not know, or undefined
const looksOf = ({shape = []}, props, styles) => {
  const flags = shape[1] || 0;
  const crop = {};
  [['l', 258], ['t', 256], ['r', 259], ['b', 257]].forEach(([side, id]) => {
    const part = Math.round(((props.get(id) || 0) / ONE) * 100000);
    if (part) crop[side] = part;
  });
  const turn = {
    rot: Math.round(((props.get(4) || 0) / ONE) * 60000) || undefined,
    flipH: flags & 0x40 ? 1 : undefined,
    flipV: flags & 0x80 ? 1 : undefined,
  };
  const contrast = props.get(264);
  const bright = props.get(265);
  const light = {
    bright: bright ? Math.round(Math.max(-1, Math.min(1, bright / 32768)) * 100000) : undefined,
  };
  if (contrast !== undefined && contrast !== ONE) {
    // up to one it is a part, and from there on the other way around
    light.contrast = Math.round((contrast < ONE ? (contrast / ONE) - 1 : 1 - (ONE / contrast)) * 100000);
  }
  const effects = [
    props.get(263) !== undefined &&
      props.get(263) !== -1 &&
      colorOf(props.get(263), styles) &&
      element(
        'a:clrChange',
        {},
        element('a:clrFrom', {}, element('a:srgbClr', {val: colorOf(props.get(263), styles)})),
        element('a:clrTo', {}, element('a:srgbClr', {val: colorOf(props.get(263), styles)}, element('a:alpha', {val: 0})))
      ),
    flagOf(props, 319, 2) && element('a:grayscl'),
    flagOf(props, 319, 1) && element('a:biLevel', {thresh: 50000}),
    (light.bright || light.contrast) && element('a:lum', light),
  ].filter(Boolean);
  const line = lineOf(props, styles);
  const description = props.get(897) || undefined;
  const isHidden = flagOf(props, 959, 1);
  const isPlain =
    ![crop, turn].some(changes => Object.values(changes).some(Boolean)) &&
    !effects.length &&
    !line &&
    !description &&
    !isHidden;
  return isPlain ? undefined : {crop, turn, effects, line, description, isHidden};
};

const cornerOf = (tag, place) =>
  element(
    tag,
    {},
    `<xdr:col>${place.nativeCol}</xdr:col><xdr:colOff>${place.nativeColOff}</xdr:colOff>`,
    `<xdr:row>${place.nativeRow}</xdr:row><xdr:rowOff>${place.nativeRowOff}</xdr:rowOff>`
  );

// The drawing of one sheet
class Drawing {
  // `images` are the ones of the workbook, and `partOf` makes the part of the chart in a shape
  constructor(grid, styles, images, partOf) {
    this.grid = grid;
    this.styles = styles;
    this.images = images;
    this.partOf = partOf;
    this.media = [];
    this.anchors = [];
    this.rels = [];
    this.relIds = new Map();
    // how many of the media come before
    this.after = 0;
    this.notRead = new Map();
  }

  lose(what) {
    this.notRead.set(what, (this.notRead.get(what) || 0) + 1);
  }

  rel(rel) {
    const key = rel.part ? rel.part.medium : rel.Target;
    let Id = this.relIds.get(key);
    if (!Id) {
      Id = `rId${this.rels.length + 1}`;
      this.relIds.set(key, Id);
      this.rels.push({Id, ...rel});
    }
    return Id;
  }

  add(shape) {
    const {kind, flags, anchor, children} = shape;
    // the arrow of a filter or a list, that Excel makes again, and the box of a comment
    if (flags & 0x100 || kind === 25) return;
    if (kind === CHART) {
      // one without a place is counted by the caller
      if (anchor && anchor.length === 9) this.chart(shape);
      return;
    }
    if (kind === PICTURE && !children && anchor && anchor.length === 9) this.picture(shape);
    else this.lose('shapes');
  }

  chart(shape) {
    const part = this.partOf(shape);
    if (!part) return;
    const Id = `rId${this.rels.length + 1}`;
    this.rels.push({Id, Type: RelType.Chart, part});
    const own = 1024 + shape.id;
    const {tl, br, editAs} = this.grid.rangeOf(shape.anchor);
    const props = propsOf(shape);
    const about = {descr: props.get(897) || undefined, hidden: flagOf(props, 959, 1)};
    const xml = element(
      'xdr:twoCellAnchor',
      {editAs},
      cornerOf('xdr:from', tl),
      cornerOf('xdr:to', br),
      chartFrame(own, props.get(896) || `Chart ${shape.id}`, Id, about),
      element('xdr:clientData')
    );
    this.anchors.push({xml, ids: [own], after: this.after});
  }

  picture(shape) {
    const props = propsOf(shape);
    const imageId = this.images.idOf(props.get(260));
    if (imageId === undefined) {
      this.lose('images');
      return;
    }
    // the document in a picture, of Word or another program
    if (shape.has.includes(9)) this.lose('embeddedObjects');
    const range = this.grid.rangeOf(shape.anchor);
    const medium = {type: 'image', imageId, range};
    const hyperlink = props.get(898);
    if (hyperlink) medium.hyperlinks = {hyperlink, tooltip: props.get(909)};
    const looks = looksOf(shape, props, this.styles);
    if (looks) {
      medium.isInShape = true;
      this.anchors.push(this.anchorOf(medium, shape, props, looks));
    } else {
      this.after++;
    }
    this.media.push(medium);
  }

  anchorOf({imageId, range, hyperlinks}, {id}, props, looks) {
    const {crop, turn, effects, line, description, isHidden} = looks;
    const medium = this.images.media[imageId];
    const contentType = `image/${{emf: 'x-emf', wmf: 'x-wmf'}[medium.extension] || medium.extension}`;
    const name = `xl/media/image${imageId + 1}.${medium.extension}`;
    const image = this.rel({Type: RelType.Image, part: {name, contentType, medium}});
    const link = hyperlinks && this.rel({Type: RelType.Hyperlink, Target: hyperlinks.hyperlink, TargetMode: 'External'});
    const {x, y, cx, cy} = this.grid.boxOf(range);
    const own = 1024 + id;
    const xml = element(
      'xdr:twoCellAnchor',
      {editAs: range.editAs},
      cornerOf('xdr:from', range.tl),
      cornerOf('xdr:to', range.br),
      element(
        'xdr:pic',
        {},
        element(
          'xdr:nvPicPr',
          {},
          element(
            'xdr:cNvPr',
            {id: own, name: props.get(896) || `Picture ${id}`, descr: description, hidden: isHidden ? 1 : undefined},
            link &&
              element('a:hlinkClick', {
                'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
                'r:id': link,
                tooltip: hyperlinks.tooltip,
              })
          ),
          element('xdr:cNvPicPr', {}, element('a:picLocks', {noChangeAspect: 1}))
        ),
        element(
          'xdr:blipFill',
          {},
          element(
            'a:blip',
            {'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'r:embed': image},
            effects
          ),
          Object.keys(crop).length && element('a:srcRect', crop),
          element('a:stretch', {}, element('a:fillRect'))
        ),
        element(
          'xdr:spPr',
          {},
          element('a:xfrm', turn, element('a:off', {x, y}), element('a:ext', {cx, cy})),
          element('a:prstGeom', {prst: 'rect'}, element('a:avLst')),
          line
        )
      ),
      element('xdr:clientData')
    );
    return {xml, ids: [own], after: this.after};
  }

  get preserved() {
    return this.anchors.length ? {anchors: this.anchors, rels: this.rels} : undefined;
  }
}

const INSETS = [
  [129, 91440],
  [130, 45720],
  [131, 91440],
  [132, 45720],
];

// what goes to `cell.note`: [row, column, flags, shape, author, text]
const noteOf = ([, , flags, , author, own], shape, grid, styles) => {
  const {text = own || '', runs = [], anchor, textFlags = 0x200, flags: objectFlags = 1} = shape || {};
  const texts = [];
  // the last one says only where the text ends
  for (let i = 0; i < runs.length; i += 2) {
    const from = runs[i];
    const to = i + 2 < runs.length ? runs[i + 2] : text.length;
    if (i === 0 && from > 0) texts.push({text: text.slice(0, from)});
    if (to > from && from < text.length) {
      const font = styles.font(runs[i + 1]);
      texts.push(font ? {font, text: text.slice(from, to)} : {text: text.slice(from, to)});
    }
  }
  if (!texts.length) texts.push({text});
  const note = {texts};
  if (author) note.author = author;
  if (flags & 2) note.visible = true;
  if (!shape) return note;

  const props = propsOf(shape);
  if (!flagOf(props, 191, 3)) {
    // in centimeters
    const inset = INSETS.map(([id, value]) => Math.round((props.has(id) ? props.get(id) : value) / 3600) / 100);
    note.margins = {insetmode: 'custom', inset};
  }
  note.protection = {
    locked: objectFlags & 1 ? 'True' : 'False',
    lockText: textFlags & 0x200 ? 'True' : 'False',
  };
  if (anchor && anchor.length === 9) {
    const range = grid.rangeOf(anchor);
    note.editAs = {twoCell: 'twoCells', oneCell: 'oneCells'}[range.editAs] || 'absolute';
    const size = grid.sizeOf(range);
    // a note over hidden rows has none
    if (isSize(size)) note.size = size;
  }
  return note;
};

module.exports = {Drawing, noteOf};
