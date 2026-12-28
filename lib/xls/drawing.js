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
const {Controls, isKnownControl, wrap} = require('./controls');
const {partsOf, partXml} = require('./shape-parts');
const {fromOld, ROUNDED} = require('./old-objects');
const {documentIn} = require('./links');
const {isWordArt, wordsOf, wordArtOf} = require('./word-art');
const {ShapeLooks, propsOf, flagOf, turnOf, straight, frameOf, piecesOf, geometryOf, LINE, DASHES, ONE} = require('./shapes');

const lettersOf = text => text.replace(/\s+/g, '');
const HALF_TURN = 10800000;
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

const CONTENT_TYPES = {emf: 'x-emf', wmf: 'x-wmf', svg: 'svg+xml', wdp: 'vnd.ms-photo'};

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
const looksOf = (shape, props, styles, looks) => {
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
  const fill = flagOf(props, 447, 4) ? looks.fillOf(props) : {};
  const shadow = looks.shadowOf(props);
  const description = props.get(897) || undefined;
  const isHidden = flagOf(props, 959, 1);
  const isPlain =
    ![crop, turn].some(changes => Object.values(changes).some(Boolean)) &&
    !effects.length &&
    !line &&
    !fill.xml &&
    !shadow.xml &&
    shape.preset !== ROUNDED &&
    !description &&
    !isHidden;
  return isPlain ? undefined : {crop, turn, effects, line, fill, shadow, description, isHidden};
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

// The cells that a picture shows as they are now. MS-ODRAWXML 2.3.19
const cameraOf = cells =>
  element(
    'a:extLst',
    {},
    element(
      'a:ext',
      {uri: '{84589F7E-364E-4C9E-8A38-B11213B215E9}'},
      element('a14:cameraTool', {
        'xmlns:a14': 'http://schemas.microsoft.com/office/drawing/2010/main',
        cellRange: cells,
      })
    )
  );

const hasPlace = ({anchor}) => !!anchor && anchor.length === 9;

// The drawing of one sheet
class Drawing {
  // `images` are the ones of the workbook, `partOf` makes the part of the chart in a shape, `usual`
  // has the properties of all the shapes, and `connections` six numbers for each line that holds on
  // to other shapes. `media` are the pictures in what Excel 2007 says about the shapes
  constructor(options) {
    const {grid, styles, images, partOf, media = [], hasTheme = true, usual = [], connections = [], renamed} = options;
    const {isDialog, isVml, links = []} = options;
    this.isDialog = isDialog;
    // if a control is only in the VML
    this.isVml = isVml;
    this.grid = grid;
    this.files = media;
    this.links = links;
    this.hasTheme = hasTheme;
    this.styles = styles;
    this.images = images;
    this.partOf = partOf;
    this.usual = new Map(usual);
    this.renamed = new Map(renamed);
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
    this.controls = new Controls(styles, this.looks, {isDialog, isVml});
    // the ones that have no place in the drawing yet
    this.waiting = [];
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
  image(medium, Type = RelType.Image) {
    return this.rel({Type, part: this.imagePart(medium)});
  }

  imagePart(medium) {
    const contentType = `image/${CONTENT_TYPES[medium.extension] || medium.extension}`;
    return {name: `xl/media/${medium.name}.${medium.extension}`, contentType, medium};
  }

  // The rel of what a shape of Excel 2007 uses: the target of a link, or the place of a picture
  target({target, isLayer}) {
    if (typeof target === 'string') return this.link(target);
    const medium = this.images.media[this.images.idOfFile(this.files[target])];
    return this.image(medium, isLayer ? RelType.PhotoLayer : undefined);
  }

  // one to a place in the workbook is not of the outside
  link(target) {
    const isInside = target.startsWith('#');
    return this.rel({Type: RelType.Hyperlink, Target: target, TargetMode: isInside ? undefined : 'External'});
  }

  // What Excel 2007 says about a shape, or undefined. An older program may have changed only the rest,
  // so what both say must be the same
  partsOf(shape, props) {
    const {type} = shape.package || {};
    // a picture from another program says nothing more there
    if (!props.has(937) || (type === 'other' && shape.kind === PICTURE)) return undefined;
    // it is asked for twice
    if ('parts' in shape) return shape.parts;
    const parts = type && type !== 'other' && partsOf(shape.package, shape.text);
    const isSame = (color, now) => color === undefined || color === now;
    const turn = turnOf(shape, props);
    const isGood =
      parts &&
      (this.hasTheme || !parts.hasTheme) &&
      (shape.kind === PICTURE) === !!parts.picture &&
      ['rot', 'flipH', 'flipV'].every(name => parts.turn[name] === turn[name]) &&
      isSame(parts.fillColor, this.looks.foreOf(props)) &&
      isSame(parts.lineColor, this.looks.inkOf(props));
    if (!isGood || parts.isLost) this.lose('shapeParts');
    shape.parts = isGood ? parts : undefined;
    return shape.parts;
  }

  partXml(node) {
    return node && partXml(node, link => this.target(link));
  }

  // The looks of a shape in a box
  looksXml({looks, fill, turn}, box, props) {
    const list = looks.children
      .filter(({tag}) => tag !== 'a:xfrm')
      // the group is as in the old records, and those say what is in the shape
      .map(node => (node === fill && fill.tag === 'a:grpFill' ? this.looks.fillOf(props).xml : this.partXml(node)));
    return element('xdr:spPr', looks.attributes, frameOf(straight(box, turn), turn), list);
  }

  // All the shapes of the sheet, from the one behind the others to the one in front
  addAll(list) {
    const shapes = list.map(fromOld);
    // a line may hold on to a shape that comes after it
    this.number(shapes);
    shapes.forEach(shape => this.add(shape));
  }

  // The box of a shape of Excel 5.0 in a group, that has its place in cells as the others
  boxOf({cells}) {
    return this.grid.boxOf(this.grid.rangeOf(cells));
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
    if (kind === PICTURE && !children && hasPlace(shape) && !this.contentOf(shape)) {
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
    this.hasDrawn = false;
    const xml = this.node(shape, this.grid.boxOf(range), ids);
    const controls = this.waiting.splice(0);
    const put = one => this.anchor(one.place, one.xml, [one.own], one.flags, wrap);
    // one that was behind all the rest of its group is behind it now, and the others are in front
    controls.filter(({isBehind}) => isBehind).forEach(put);
    if (xml) this.anchor(range, xml, ids, shape.flags);
    controls.filter(({isBehind}) => !isBehind).forEach(put);
  }

  anchor({tl, br, editAs}, xml, ids, flags, around = text => text) {
    const corners = [cornerOf('xdr:from', tl), cornerOf('xdr:to', br)];
    this.anchors.push({
      xml: around(element('xdr:twoCellAnchor', {editAs}, corners, xml, clientData(flags))),
      ids,
      after: this.after,
    });
  }

  // The XML of a shape in a box of the sheet, or undefined. The numbers of the shapes in it go to `ids`
  node(shape, box, ids, outer) {
    const {kind, children} = shape;
    // the flag is for one that is not there any more
    if (((shape.shape || [])[1] || 0) & 8) return undefined;
    const props = propsOf(shape, kind === PICTURE || kind === CHART || shape.old ? undefined : this.usual);
    const action = shape.action || outer;
    // a macro that is not known
    if ((shape.has || []).includes(4) && !shape.action && !isControl(kind)) this.lose('shapeParts');
    // it may be in another workbook
    const isOfOtherFile = /^'?\[\d+\]/.test(action || '');
    const macro = action && !isOfOtherFile ? `[0]!${action}` : action || '';
    let xml;
    if (children) xml = this.group(shape, props, box, ids, action);
    else if (kind === CHART) xml = this.chart(shape, props, box, macro, outer !== undefined || !hasPlace(shape));
    else if (this.object(shape, props, box, macro)) xml = undefined;
    else if (kind === PICTURE) xml = this.pictureNode(shape, props, box, macro);
    else if (isControl(kind)) this.control(shape, box, macro);
    else xml = this.shape(shape, props, box, macro);
    if (xml) {
      ids.push(shape.own);
      this.hasDrawn = true;
    }
    return xml;
  }

  // where a click goes. Some names of cells have another one in an .xlsx
  targetOf(props) {
    const target = props.get(898);
    if (!target || !target.startsWith('#')) return target;
    // it may have its sheet before it
    const at = target.lastIndexOf('!') + 1 || 1;
    const name = this.renamed.get(target.slice(at).toLowerCase());
    return name ? target.slice(0, at) + name : target;
  }

  // What every shape has: a number, a name, a text for the blind, and maybe a link
  about({own, id, kind, preset}, props, {title, link: other, more = []} = {}) {
    const usual = (kind === undefined && preset === 202 && 'Text Box') || (isWordArt(preset) && 'WordArt') || NAMES[kind] || 'AutoShape';
    const target = this.targetOf(props);
    return element(
      'xdr:cNvPr',
      {
        id: own,
        name: props.get(896) || `${usual} ${id || own}`,
        descr: props.get(897) || undefined,
        hidden: flagOf(props, 959, 1) ? 1 : undefined,
        title,
      },
      target
        ? element('a:hlinkClick', {
          'xmlns:r': RELATIONSHIPS,
          'r:id': this.link(target),
          tooltip: props.get(909) || undefined,
        })
        : this.partXml(other),
      more.map(node => this.partXml(node))
    );
  }

  // A button, a list or another one. oxcel does not know how an .xlsx has one in a group, so it comes
  // out of there
  control(shape, box, macro) {
    const {kind, control, own, flags, has, old} = shape;
    if (!isKnownControl(kind, this.isDialog) || !control) {
      this.lose('formControls');
      return;
    }
    const isInGroup = !hasPlace(shape);
    // a cell or a macro that is not known, or a list that is cut
    // an .xlsx has no place for the number of the list of a text field, nor the other way
    const {list = [], edit = []} = control;
    const hasPartner = (list[2] & 4 && list[3]) || edit[3];
    const isCut = control.isCut || (old && !old.isKnown);
    const isUnknown = control.link === null || control.range === null || (has.includes(4) && !macro);
    const isPart = isUnknown || isCut || hasPartner;
    if (isInGroup || isPart) this.lose('controlParts');
    const place = isInGroup ? this.grid.rangeIn(box) : this.grid.rangeOf(shape.anchor);
    const about = (name, mark) => element('xdr:cNvPr', {id: own, name, hidden: 1}, mark);
    const xml = this.controls.add(shape, {box, place, macro, cornerOf, about});
    if (!this.isVml) this.waiting.push({xml, place, own, flags, isBehind: !this.hasDrawn});
  }

  group(shape, props, box, ids, action) {
    // it has more groups in groups than the engine follows
    if (shape.isCut) this.lose('shapes');
    if (props.has(937)) this.lose('shapeParts');
    const turn = turnOf(shape, props);
    const inside = straight(box, turn);
    const [left = 0, top = 0, right = 0, bottom = 0] = shape.group || [];
    const [wide, high] = [right - left, bottom - top];
    // the places in a group are parts of its size
    const [across, down] = [wide > 0 ? inside.cx / wide : 0, high > 0 ? inside.cy / high : 0];
    const children = shape.children
      .map(child => {
        const [x1 = 0, y1 = 0, x2 = 0, y2 = 0] = child.child || [];
        const place = child.cells ? this.boxOf(child) : {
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
    const locks = textFlags & 0x200 || !(flags & 1) ? undefined : 0;
    const parts = this.partsOf(shape, props);
    if (parts) {
      const {style, body, isTextBox} = parts;
      if (link === null) this.lose('shapeParts');
      const all = [this.looksXml(parts, box, props), this.partXml(style), this.partXml(body)];
      return parts.isLine
        ? this.connector(shape, props, macro, all, parts)
        : this.box(shape, props, {macro, textlink: link || '', fLocksText: locks}, isTextBox, all, parts);
    }
    if (isWordArt(preset)) {
      if (wordsOf(props)) return this.wordArt(shape, props, box, {macro, textlink: link || '', fLocksText: locks});
      if (!(text && text.trim())) {
        this.lose('shapes');
        return undefined;
      }
    }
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
    // it stands out of the page, or is seen from another side
    const isMore = flagOf(props, 703, 3) || flagOf(props, 639, 0);
    // words with a form of their own, in a shape that is not for them
    const isWords = flagOf(props, 255, 14) && wordsOf(props) !== undefined;
    const isCut = shape.old && !shape.old.isKnown;
    const isPart = isLost || fill.isLost || line.isLost || shadow.isLost;
    const isAny = isPart || isCut || isMore || isWords || link === null;
    // one with a package that is not good is counted already
    if (isAny && !props.has(937)) this.lose('shapeParts');
    const properties = element('xdr:spPr', {}, frameOf(inside, turn), geometry, fill.xml, line.xml, shadow.xml);
    if (isConnector) return this.connector(shape, props, macro, properties);
    const isTextBox = kind === TEXT_BOX || (kind === undefined && preset === 202);
    return this.box(shape, props, {macro, textlink: link || '', fLocksText: locks}, isTextBox, [
      properties,
      text !== undefined && this.looks.textOf(shape, props),
    ]);
  }

  wordArt(shape, props, box, attributes) {
    const turn = turnOf(shape, props);
    const {flipH, flipV} = turn;
    const inside = straight(box, turn);
    // the text of an .xlsx turns with its shape, but Excel may not show it in a mirror
    const isMirror = !flipH !== !flipV;
    const place = flipH && flipV ? {rot: ((turn.rot || 0) + HALF_TURN) % (2 * HALF_TURN) || undefined} : turn;
    const {looks, text, isLost} = wordArtOf(shape.preset, props, inside, this.looks);
    const isMore = flagOf(props, 703, 3) || flagOf(props, 639, 0);
    // a shape has only one text
    const other = lettersOf(shape.text || '');
    const isTwo = other !== '' && other !== lettersOf(wordsOf(props));
    if ((isLost || isMirror || isMore || isTwo || shape.link === null) && !props.has(937)) this.lose('shapeParts');
    const geometry = element('a:prstGeom', {prst: 'rect'}, element('a:avLst'));
    const properties = element('xdr:spPr', {}, frameOf(inside, place), geometry, looks);
    return this.box(shape, props, attributes, false, [properties, text]);
  }

  connector(shape, props, macro, looks, parts) {
    const own = element(
      'xdr:cNvCxnSpPr',
      {},
      locksOf('a:cxnSpLocks', props, SHAPE_LOCKS),
      this.ends(shape, parts && parts.points)
    );
    return element('xdr:cxnSp', {macro}, element('xdr:nvCxnSpPr', {}, this.about(shape, props, parts), own), looks);
  }

  box(shape, props, attributes, isTextBox, looks, parts) {
    const own = element('xdr:cNvSpPr', {txBox: isTextBox ? 1 : undefined}, locksOf('a:spLocks', props, TEXT_LOCKS));
    return element('xdr:sp', attributes, element('xdr:nvSpPr', {}, this.about(shape, props, parts), own), looks);
  }

  // The shapes that a line holds on to. `points` are the ones of Excel 2007
  ends({shape = []}, points = []) {
    return (this.joined.get(shape[0]) || []).map(([id, old], i) => {
      if (!id) return undefined;
      const other = this.numbers.get(id);
      const idx = points[i] === undefined ? old : points[i];
      // the points of a shape that the user drew have no numbers in the old records
      const isKnown = other && idx < 1000 && !other.children && (idx === points[i] || !propsOf(other).has(325));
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

  // the cells that a picture shows
  cellsIn({camera}) {
    return camera;
  }

  // what is in a picture: its data, or where it is
  contentOf({data}) {
    // a sheet with macros has no other place for it than the VML, so there it is only a picture
    if (!data || this.isVml) return undefined;
    if (data.link) {
      const source = documentIn(this.links, data.link);
      return source && {source};
    }
    const file = this.files[data.file];
    return file && {bytes: file.data};
  }

  // A picture with a document of another program or an ActiveX control in it, in a box of the sheet. An
  // .xlsx cannot have it in a group, so it comes out of there. False if what is in it is not known
  object(shape, props, box, macro) {
    const {data, own, flags} = shape;
    const content = this.contentOf(shape);
    if (!content) return false;
    const isInGroup = !hasPlace(shape);
    if (isInGroup || data.cell === null || data.range === null || data.license === null) this.lose('controlParts');
    const medium = this.images.media[this.imageOf(shape, props)];
    if (!medium && (props.get(260) || shape.medium !== undefined)) this.lose('images');
    const place = isInGroup ? this.grid.rangeIn(box) : this.grid.rangeOf(shape.anchor);
    const xml = this.controls.addObject(shape, {
      box,
      place,
      macro,
      cornerOf,
      about: (name, mark) => element('xdr:cNvPr', {id: own, name, hidden: 1}, mark),
      ...content,
      image: medium && this.imagePart(medium),
    });
    this.waiting.push({xml, place, own, flags, isBehind: !this.hasDrawn});
    return true;
  }

  // The number of the image of a picture. One of Excel 5.0 has its own, that other pictures may have too
  imageOf({old, medium}, props) {
    if (!old) return this.images.idOf(props.get(260));
    return medium === undefined ? undefined : this.images.idOfFile(this.files[medium]);
  }

  picture(shape) {
    const props = propsOf(shape);
    const imageId = this.imageOf(shape, props);
    if (imageId === undefined) {
      this.lose('images');
      return;
    }
    const {flags, action} = shape;
    const range = this.grid.rangeOf(shape.anchor);
    const medium = {type: 'image', imageId, range};
    const hyperlink = this.targetOf(props);
    if (hyperlink) medium.hyperlinks = {hyperlink, tooltip: props.get(909)};
    // ExcelJS has no place for some of what a picture may have
    const hasMore = this.partsOf(shape, props) || looksOf(shape, props, this.styles, this.looks) || this.cellsIn(shape);
    if (hasMore || action || (flags & 17) !== 17) {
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
    const medium = this.images.media[this.imageOf(shape, props)];
    if (!medium) {
      this.lose('images');
      return undefined;
    }
    const cells = this.cellsIn(shape);
    // the document in a picture, of Word or another program
    if (shape.has.includes(9) && !cells) this.lose('embeddedObjects');
    const parts = this.partsOf(shape, props);
    const about = element(
      'xdr:nvPicPr',
      {},
      this.about(shape, props, parts),
      element('xdr:cNvPicPr', {}, element('a:picLocks', {noChangeAspect: 1}), cells && cameraOf(cells))
    );
    if (parts) {
      const all = [about, this.partXml(parts.picture), this.looksXml(parts, box, props), this.partXml(parts.style)];
      return element('xdr:pic', {macro: macro || undefined}, all);
    }
    const {crop, effects, line, fill = {}, shadow = {}} = looksOf(shape, props, this.styles, this.looks) || {};
    if ((fill.isLost || shadow.isLost) && !props.has(937)) this.lose('shapeParts');
    const turn = turnOf(shape, props);
    return element(
      'xdr:pic',
      {macro: macro || undefined},
      about,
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
        geometryOf(shape.preset === ROUNDED ? ROUNDED : 1, props, box).xml,
        fill.xml,
        line,
        shadow.xml
      )
    );
  }

  // {elements, drawing, rels, vml}, where `elements` are those of the sheet
  get preserved() {
    const {anchors, rels} = this;
    const controls = this.controls.preserved;
    if (!anchors.length && !controls) return undefined;
    return {...controls, ...(anchors.length && {drawing: {anchors, rels}})};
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

module.exports = {Drawing, noteOf, COMMENT};
