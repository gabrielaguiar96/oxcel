// The pictures, shapes and comments of an .xls, from what the engine reads.
//
// A picture that is only a picture goes to the media of its sheet. One that is cut, turned or has
// something else that ExcelJS does not model is there too, but the file gets it as `preserved`, as
// if it came from an .xlsx. See ../xlsx/preserve-read.js
/* eslint-disable no-bitwise, no-mixed-operators */
const RelType = require('../xlsx/rel-type');
const {isSize} = require('../xlsx/note-place');
const {clamp} = require('./grid');
const {element} = require('./xml');
const {chartFrame} = require('./chart');
const {ShapeLooks, propsOf, flagOf, turnOf, straight, frameOf, piecesOf, geometryOf, LINE, DASHES, ONE} = require('./shapes');

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

// what a shape is for Excel
const CHART = 5;
const TEXT_BOX = 6;
const BUTTON = 7;
const PICTURE = 8;
const COMMENT = 25;
const isControl = kind => kind === BUTTON || (kind >= 11 && kind <= 20);
// the names that Excel gives to new ones
const NAMES = {0: 'Group', 1: 'Line', 2: 'Rectangle', 3: 'Oval', 4: 'Arc', 5: 'Chart', 6: 'Text Box', 8: 'Picture', 9: 'Freeform'};

// the numbers of the formats for words with a form of their own, like those of WordArt
const isWordArt = type => (type >= 24 && type <= 31) || (type >= 136 && type <= 175);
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
const looksOf = (shape, props, styles) => {
  const crop = {};
  [['l', 258], ['t', 256], ['r', 259], ['b', 257]].forEach(([side, id]) => {
    const part = Math.round(((props.get(id) || 0) / ONE) * 100000);
    if (part) crop[side] = part;
  });
  const turn = turnOf(shape, props);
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

// How a click, a lock and the printer see a shape
const clientData = (flags = 17) =>
  element('xdr:clientData', {
    fLocksWithSheet: flags & 1 ? undefined : 0,
    fPrintsWithSheet: flags & 16 ? undefined : 0,
  });

// What the user may not do with a shape
const LOCKS = [
  [0, 'noGrp'],
  [5, 'noSelect'],
  [8, 'noRot'],
  [7, 'noChangeAspect'],
  [6, 'noMove'],
];
const SHAPE_LOCKS = [...LOCKS, [3, 'noEditPoints'], [1, 'noAdjustHandles']];
const TEXT_LOCKS = [...SHAPE_LOCKS, [2, 'noTextEdit']];

const locksOf = (tag, props, names) => {
  const locks = {};
  names.forEach(([bit, name]) => {
    if (flagOf(props, 127, bit)) locks[name] = 1;
  });
  return Object.keys(locks).length > 0 && element(tag, locks);
};

const hasPlace = ({anchor}) => !!anchor && anchor.length === 9;

// The drawing of one sheet
class Drawing {
  // `images` are the ones of the workbook, `partOf` makes the part of the chart in a shape, `usual`
  // has the properties of all the shapes, and `connections` six numbers for each line that holds on
  // to other shapes
  constructor({grid, styles, images, partOf, usual = [], connections = []}) {
    this.grid = grid;
    this.styles = styles;
    this.images = images;
    this.partOf = partOf;
    this.usual = new Map(usual);
    this.media = [];
    this.anchors = [];
    this.rels = [];
    this.relIds = new Map();
    // how many of the media come before
    this.after = 0;
    this.notRead = new Map();
    this.looks = new ShapeLooks(
      styles,
      medium => this.image(medium),
      number => this.images.media[this.images.idOf(number)]
    );
    this.numbers = new Map();
    this.taken = new Set();
    this.lastNumber = 1 << 17;
    this.joined = new Map();
    for (let i = 0; i + 6 <= connections.length; i += 6) {
      const [, from, to, line, fromPoint, toPoint] = connections.slice(i, i + 6);
      this.joined.set(line, [[from, fromPoint], [to, toPoint]]);
    }
  }

  lose(what) {
    this.notRead.set(what, (this.notRead.get(what) || 0) + 1);
  }

  rel(rel) {
    const key = rel.part ? rel.part.medium || rel.part : rel.Target;
    let Id = this.relIds.get(key);
    if (!Id) {
      Id = `rId${this.rels.length + 1}`;
      this.relIds.set(key, Id);
      this.rels.push({Id, ...rel});
    }
    return Id;
  }

  // The rel of a picture
  image(medium) {
    const contentType = `image/${{emf: 'x-emf', wmf: 'x-wmf'}[medium.extension] || medium.extension}`;
    const name = `xl/media/${medium.name}.${medium.extension}`;
    return this.rel({Type: RelType.Image, part: {name, contentType, medium}});
  }

  // All the shapes of the sheet, from the one behind the others to the one in front
  addAll(shapes) {
    // a line may hold on to a shape that comes after it
    this.number(shapes);
    shapes.forEach(shape => this.add(shape));
  }

  // A number for each shape, that nobody else has
  number(shapes) {
    shapes.forEach(shape => {
      let own = 1024 + (shape.id || 0);
      if (!shape.id || this.taken.has(own)) own = ++this.lastNumber;
      this.taken.add(own);
      shape.own = own;
      if (shape.shape) this.numbers.set(shape.shape[0], shape);
      if (shape.children) this.number(shape.children);
    });
  }

  add(shape) {
    const {kind, flags, children} = shape;
    // the arrow of a filter or a list, that Excel makes again, and the box of a comment
    if (flags & 0x100 || kind === COMMENT) return;
    if (kind === PICTURE && !children && hasPlace(shape)) {
      this.picture(shape);
      return;
    }
    if (!hasPlace(shape)) {
      // a chart without a place is counted by the caller
      if (kind !== CHART) this.lose(isControl(kind) ? 'formControls' : 'shapes');
      return;
    }
    const range = this.grid.rangeOf(shape.anchor);
    const ids = [];
    const xml = this.node(shape, this.grid.boxOf(range), ids);
    if (xml) this.anchor(range, xml, ids, shape.flags);
  }

  anchor({tl, br, editAs}, xml, ids, flags) {
    this.anchors.push({
      xml: element('xdr:twoCellAnchor', {editAs}, cornerOf('xdr:from', tl), cornerOf('xdr:to', br), xml, clientData(flags)),
      ids,
      after: this.after,
    });
  }

  // The XML of a shape in a box of the sheet, or undefined. The numbers of the shapes in it go to `ids`
  node(shape, box, ids, outer) {
    const {kind, children} = shape;
    // the flag is for one that is not there any more
    if (((shape.shape || [])[1] || 0) & 8) return undefined;
    const props = propsOf(shape, kind === PICTURE || kind === CHART ? undefined : this.usual);
    const action = shape.action || outer;
    // what a click on it does may be in another workbook
    if ((shape.has || []).includes(4) && !shape.action && !isControl(kind)) this.lose('shapeParts');
    const macro = action ? `[0]!${action}` : '';
    let xml;
    if (children) xml = this.group(shape, props, box, ids, action);
    else if (kind === CHART) xml = this.chart(shape, props, box, macro, outer !== undefined || !hasPlace(shape));
    else if (kind === PICTURE) xml = this.pictureNode(shape, props, box, macro);
    else if (isControl(kind)) this.lose('formControls');
    else if (isWordArt(shape.preset)) this.lose('shapes');
    else xml = this.shape(shape, props, box, macro);
    if (xml) ids.push(shape.own);
    return xml;
  }

  // What every shape has: a number, a name, a text for the blind, and maybe a link
  about({own, id, kind, preset}, props) {
    const usual = kind === undefined && preset === 202 ? 'Text Box' : NAMES[kind] || 'AutoShape';
    const target = props.get(898);
    // one to a place in the workbook is not of the outside
    const link =
      target &&
      this.rel({Type: RelType.Hyperlink, Target: target, TargetMode: target.startsWith('#') ? undefined : 'External'});
    return element(
      'xdr:cNvPr',
      {
        id: own,
        name: props.get(896) || `${usual} ${id || own}`,
        descr: props.get(897) || undefined,
        hidden: flagOf(props, 959, 1) ? 1 : undefined,
      },
      link &&
        element('a:hlinkClick', {'xmlns:r': RELATIONSHIPS, 'r:id': link, tooltip: props.get(909) || undefined})
    );
  }

  group(shape, props, box, ids, action) {
    // it has more groups in groups than the engine follows
    if (shape.isCut) this.lose('shapes');
    const turn = turnOf(shape, props);
    const inside = straight(box, turn);
    const [left = 0, top = 0, right = 0, bottom = 0] = shape.group || [];
    const [wide, high] = [right - left, bottom - top];
    // the places in a group are parts of its size
    const [across, down] = [wide > 0 ? inside.cx / wide : 0, high > 0 ? inside.cy / high : 0];
    const children = shape.children
      .map(child => {
        const [x1 = 0, y1 = 0, x2 = 0, y2 = 0] = child.child || [];
        const place = {
          x: inside.x + (Math.min(x1, x2) - left) * across,
          y: inside.y + (Math.min(y1, y2) - top) * down,
          cx: Math.abs(x2 - x1) * across,
          cy: Math.abs(y2 - y1) * down,
        };
        return this.node(child, place, ids, action || null);
      })
      .filter(Boolean);
    if (!children.length) return undefined;
    const same = [['a:chOff', 'x', 'y'], ['a:chExt', 'cx', 'cy']].map(([tag, one, two]) =>
      element(tag, {[one]: Math.round(inside[one]), [two]: Math.round(inside[two])})
    );
    return element(
      'xdr:grpSp',
      {},
      element(
        'xdr:nvGrpSpPr',
        {},
        this.about({...shape, kind: 0}, props),
        element('xdr:cNvGrpSpPr', {}, locksOf('a:grpSpLocks', props, LOCKS))
      ),
      element('xdr:grpSpPr', {}, frameOf(inside, turn, 'a:xfrm', same)),
      children
    );
  }

  shape(shape, props, box, macro) {
    const {kind, preset, flags = 1, text, textFlags = 0x200, link} = shape;
    const turn = turnOf(shape, props);
    const inside = straight(box, turn);
    const {xml: geometry, isUpsideDown, isLost} = geometryOf(preset, props, inside);
    if (isUpsideDown) turn.flipV = turn.flipV ? undefined : 1;
    // a line has nothing inside
    const isLine = preset === LINE || (preset >= 32 && preset <= 40);
    const isConnector = isLine && !(text && text.trim());
    const fill = isLine ? {} : this.looks.fillOf(props);
    const line = this.looks.lineOf(props);
    const shadow = this.looks.shadowOf(props);
    // it stands out of the page, is seen from another side, or Excel 2007 knows more about it
    const isMore = flagOf(props, 703, 3) || flagOf(props, 639, 0) || props.has(937);
    if (isLost || fill.isLost || line.isLost || shadow.isLost || isMore || link === null) this.lose('shapeParts');
    const properties = element('xdr:spPr', {}, frameOf(inside, turn), geometry, fill.xml, line.xml, shadow.xml);
    const about = this.about(shape, props);
    if (isConnector) {
      return element(
        'xdr:cxnSp',
        {macro},
        element(
          'xdr:nvCxnSpPr',
          {},
          about,
          element('xdr:cNvCxnSpPr', {}, locksOf('a:cxnSpLocks', props, SHAPE_LOCKS), this.ends(shape))
        ),
        properties
      );
    }
    const isTextBox = kind === TEXT_BOX || (kind === undefined && preset === 202);
    return element(
      'xdr:sp',
      {macro, textlink: link || '', fLocksText: textFlags & 0x200 || !(flags & 1) ? undefined : 0},
      element(
        'xdr:nvSpPr',
        {},
        about,
        element('xdr:cNvSpPr', {txBox: isTextBox ? 1 : undefined}, locksOf('a:spLocks', props, TEXT_LOCKS))
      ),
      properties,
      text !== undefined && this.looks.textOf(shape, props)
    );
  }

  // The shapes that a line holds on to
  ends({shape = []}) {
    return (this.joined.get(shape[0]) || []).map(([id, idx], i) => {
      if (!id) return undefined;
      const other = this.numbers.get(id);
      // the points of a shape that the user drew have no numbers here
      const isKnown = other && idx < 1000 && !other.children && !propsOf(other).has(325);
      if (!isKnown) {
        this.lose('shapeParts');
        return undefined;
      }
      return element(i ? 'a:endCxn' : 'a:stCxn', {id: other.own, idx});
    });
  }

  chart(shape, props, box, macro, isInside) {
    const part = this.partOf(shape);
    if (!part) return undefined;
    const Id = this.rel({Type: RelType.Chart, part});
    return chartFrame(shape.own, props.get(896) || `Chart ${shape.id}`, Id, {
      descr: props.get(897) || undefined,
      hidden: flagOf(props, 959, 1),
      macro,
      frame: isInside ? frameOf(box, {}, 'xdr:xfrm') : undefined,
    });
  }

  picture(shape) {
    const props = propsOf(shape);
    const imageId = this.images.idOf(props.get(260));
    if (imageId === undefined) {
      this.lose('images');
      return;
    }
    const {flags, action} = shape;
    const range = this.grid.rangeOf(shape.anchor);
    const medium = {type: 'image', imageId, range};
    const hyperlink = props.get(898);
    if (hyperlink) medium.hyperlinks = {hyperlink, tooltip: props.get(909)};
    // ExcelJS has no place for some of what a picture may have
    if (looksOf(shape, props, this.styles) || action || (flags & 17) !== 17) {
      medium.isInShape = true;
      const ids = [];
      this.anchor(range, this.node(shape, this.grid.boxOf(range), ids), ids, flags);
    } else {
      if (shape.has.includes(9)) this.lose('embeddedObjects');
      this.after++;
    }
    this.media.push(medium);
  }

  pictureNode(shape, props, box, macro) {
    const medium = this.images.media[this.images.idOf(props.get(260))];
    if (!medium) {
      this.lose('images');
      return undefined;
    }
    // the document in a picture, of Word or another program
    if (shape.has.includes(9)) this.lose('embeddedObjects');
    const {crop, effects, line} = looksOf(shape, props, this.styles) || {};
    const turn = turnOf(shape, props);
    return element(
      'xdr:pic',
      {macro: macro || undefined},
      element(
        'xdr:nvPicPr',
        {},
        this.about(shape, props),
        element('xdr:cNvPicPr', {}, element('a:picLocks', {noChangeAspect: 1}))
      ),
      element(
        'xdr:blipFill',
        {},
        element('a:blip', {'xmlns:r': RELATIONSHIPS, 'r:embed': this.image(medium)}, effects),
        crop && Object.keys(crop).length && element('a:srcRect', crop),
        element('a:stretch', {}, element('a:fillRect'))
      ),
      element(
        'xdr:spPr',
        {},
        frameOf(straight(box, turn), turn),
        element('a:prstGeom', {prst: 'rect'}, element('a:avLst')),
        line
      )
    );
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
  const {text = own || '', runs, anchor, textFlags = 0x200, flags: objectFlags = 1} = shape || {};
  const texts = piecesOf(text, runs).map(piece => {
    const font = piece.font === undefined ? undefined : styles.font(piece.font);
    return font ? {font, text: piece.text} : {text: piece.text};
  });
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
