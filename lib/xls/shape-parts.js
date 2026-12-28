// Excel 2007 and later put each shape in an .xls once more, as an .xlsx has it. The old properties
// cannot say all of it: a color of the theme, a glow, a look in three dimensions. Here is what
// oxcel takes from there. The place of the shape, its name, its macro and its cell are in the old
// records, that every program changes.
//
// It goes to a file, so nothing gets there that is not known, and what is damaged is not used.
const {SaxParser} = require('../utils/sax');
const utils = require('../utils/utils');
const {element} = require('./xml');

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/';
const OFFICE = 'http://schemas.microsoft.com/office/drawing/';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NAMESPACES = {
  [`${DRAWING}main`]: 'a',
  [`${DRAWING}spreadsheetDrawing`]: 'xdr',
  // a shape in a chart has the same elements with another namespace. See chart-drawing.js
  [`${DRAWING}chartDrawing`]: 'xdr',
  [`${DRAWING}chart`]: 'c',
  // of newer versions, in an a:extLst
  [`${OFFICE}2010/main`]: 'a14',
  [`${OFFICE}2012/main`]: 'a15',
  [`${OFFICE}2014/main`]: 'a16',
  [`${OFFICE}2016/SVG/main`]: 'asvg',
  [`${OFFICE}2017/decorative`]: 'adec',
};

const MAX_DEPTH = 64;
const NAME = /^[A-Za-z][A-Za-z0-9]*$/;

// What a rel is for: these are links, and the others are pictures
const LINKS = ['a:hlinkClick', 'a:hlinkHover', 'a:hlinkMouseOver'];

// The XML as {tag, attributes, link, children, text}, or undefined. `rels` has what each id is:
// [text of a link], or [number of a picture, if it is the one before an effect]
const treeOf = (xml, rels) => {
  const root = {children: []};
  const open = [root];
  let isGood = true;
  let isLost = false;
  let hasTheme = false;
  // in something of a newer version that is not known
  let skip = 0;
  const parser = new SaxParser({xmlns: true});
  const refuse = () => {
    isGood = false;
  };
  const lose = () => {
    isLost = true;
    skip++;
  };
  const readAttributes = (node, attributes) => {
    Object.values(attributes).forEach(({name, prefix, local, uri, value}) => {
      if (name === 'xmlns' || prefix === 'xmlns') return;
      if (!prefix) {
        if (NAME.test(name)) node.attributes[name] = value;
        else refuse();
        return;
      }
      const [target, isLayer] = rels.get(value) || [];
      const isKnown =
        (local === 'embed' && typeof target === 'number' && !!isLayer === (node.tag === 'a14:imgLayer')) ||
        (local === 'id' && typeof target === 'string' && LINKS.includes(node.tag));
      if (uri === RELATIONSHIPS && isKnown && !node.link) node.link = {name: `r:${local}`, target, isLayer};
      else refuse();
    });
  };
  parser.on('error', refuse);
  parser.on('doctype', refuse);
  parser.on('cdata', refuse);
  parser.on('opentag', ({local, uri, attributes}) => {
    if (!isGood) return;
    const parent = open[open.length - 1];
    const prefix = NAMESPACES[uri];
    const isNew = parent.isNew || (parent.tag === 'a:ext' && !!parent.attributes.uri);
    if (skip || (!prefix && isNew)) {
      lose();
      return;
    }
    let isPlace = isNew;
    if (prefix === 'a') isPlace = parent !== root;
    if (prefix === 'xdr') isPlace = !/^a/.test(parent.tag);
    if (prefix === 'c') isPlace = parent === root && local === 'anchor';
    if (!prefix || !isPlace || !NAME.test(local) || open.length > MAX_DEPTH) {
      refuse();
      return;
    }
    const node = {tag: `${prefix}:${local}`, attributes: {}, children: [], text: '', isNew};
    // an action of another program, that goes nowhere
    if (LINKS.includes(node.tag) && Object.values(attributes).some(one => one.local === 'id' && !one.value)) {
      lose();
      return;
    }
    if (isNew && prefix !== 'a') node.attributes[`xmlns:${prefix}`] = uri;
    readAttributes(node, attributes);
    hasTheme = hasTheme || node.tag === 'a:schemeClr' || node.tag === 'xdr:style';
    parent.children.push(node);
    open.push(node);
  });
  parser.on('text', text => {
    if (!skip) open[open.length - 1].text += text;
  });
  parser.on('closetag', () => {
    if (!isGood) return;
    if (skip) {
      skip--;
      return;
    }
    const {children, text} = open.pop();
    if (children.length && text.trim()) refuse();
  });
  try {
    parser.write(xml).close();
  } catch (error) {
    return undefined;
  }
  return isGood && root.children.length === 1 ? {root: root.children[0], isLost, hasTheme} : undefined;
};

const childOf = (node, tag) => node && node.children.find(child => child.tag === tag);
const tagsOf = node => node.children.map(({tag}) => `${tag} `).join('');

const TAGS = {shapeXml: 'xdr:sp', connectorXml: 'xdr:cxnSp', pictureXml: 'xdr:pic'};
// in this order
const LOOKS = new RegExp(
  '^(a:xfrm )?a:(custGeom|prstGeom) (a:(no|solid|grad|blip|patt|grp)Fill )?(a:ln )?' +
    '(a:(effectLst|effectDag) )?(a:scene3d )?(a:sp3d )?(a:extLst )?$'
);
const STYLE = 'a:lnRef a:fillRef a:effectRef a:fontRef ';
const BODY = /^a:bodyPr (a:lstStyle )?(a:p )+$/;
const PICTURE = /^a:blip (a:srcRect )?(a:(tile|stretch) )?$/;

// The words in a shape, without spaces and lines
const wordsOf = text => text.replace(/[\s\0]+/g, '');
const lettersOf = node => (node.tag === 'a:t' ? node.text : node.children.map(lettersOf).join(''));

// The color of a solid fill, if it is a number
const plainColor = fill => {
  const color = fill && fill.tag === 'a:solidFill' && fill.children.length === 1 ? fill.children[0] : undefined;
  const isPlain = color && color.tag === 'a:srgbClr' && color.children.every(({tag}) => tag === 'a:alpha');
  return isPlain ? String(color.attributes.val).toUpperCase() : undefined;
};

const FILLS = /^a:(no|solid|grad|blip|patt|grp)Fill$/;
const isYes = value => value === '1' || value === 'true';
const RIGHT = 21600000;

// What the package of a shape says, or undefined if it is not good. `text` is what the old records
// have in the shape: it is not the same if another program changed only that
const partsOf = ({type, xml, rels}, text = '') => {
  const tree = treeOf(xml, new Map(rels.map(([id, ...rest]) => [id, rest])));
  if (!tree) return undefined;
  const {root, isLost, hasTheme} = tree;
  // with a place in the sheet or the chart, or in a group
  let list = /^(xdr|c):anchor$/.test(root.tag) && root.children.length === 1 ? root.children[0] : root;
  if (!/^xdr:((twoCell|oneCell|absolute|relSize|absSize)Anchor|object)$/.test(list.tag)) return undefined;
  list = list.children.filter(({tag}) => /^xdr:(sp|cxnSp|pic|grpSp|graphicFrame)$/.test(tag));
  const [shape] = list;
  if (list.length !== 1 || shape.tag !== TAGS[type]) return undefined;

  const looks = childOf(shape, 'xdr:spPr');
  const style = childOf(shape, 'xdr:style');
  const body = childOf(shape, 'xdr:txBody');
  const picture = childOf(shape, 'xdr:blipFill');
  if (!looks || !LOOKS.test(tagsOf(looks))) return undefined;
  if ((style && tagsOf(style) !== STYLE) || (body && !BODY.test(tagsOf(body)))) return undefined;
  if ((type === 'pictureXml') !== !!picture || (picture && !PICTURE.test(tagsOf(picture)))) return undefined;
  if (wordsOf(text) !== wordsOf(body ? lettersOf(body) : '')) return undefined;

  const {rot, flipH, flipV} = (childOf(looks, 'a:xfrm') || {attributes: {}}).attributes;
  const angle = Number(rot || 0);
  if (!Number.isInteger(angle)) return undefined;
  const about = shape.children[0];
  const own = childOf(about, 'xdr:cNvPr') || {attributes: {}, children: []};
  const [, kind] = about.children;
  const fill = looks.children.find(({tag}) => FILLS.test(tag));
  const line = childOf(looks, 'a:ln');
  return {
    isLost,
    hasTheme,
    turn: {
      rot: ((angle % RIGHT) + RIGHT) % RIGHT || undefined,
      flipH: isYes(flipH) ? 1 : undefined,
      flipV: isYes(flipV) ? 1 : undefined,
    },
    looks,
    fill,
    fillColor: plainColor(fill),
    lineColor: line && plainColor(line.children.find(({tag}) => FILLS.test(tag))),
    style,
    body,
    picture,
    title: own.attributes.title,
    link: childOf(own, 'a:hlinkClick'),
    // what else there is about it, like the text for a place that the mouse is over
    more: own.children.filter(({tag}) => tag === 'a:hlinkHover' || tag === 'a:extLst'),
    isLine: type === 'connectorXml',
    isTextBox: !!kind && isYes(kind.attributes.txBox),
    // the point of each of the two shapes that a line holds on to
    points: ['a:stCxn', 'a:endCxn'].map(tag => {
      const end = childOf(kind, tag);
      return end && /^\d{1,3}$/.test(end.attributes.idx) ? Number(end.attributes.idx) : undefined;
    }),
  };
};

// The XML of a part of it. `relOf` takes {target, isLayer}, and gives the id of its rel
const partXml = (node, relOf) => {
  const {tag, attributes, link, children, text} = node;
  const more = link && {'xmlns:r': RELATIONSHIPS, [link.name]: relOf(link)};
  const inside = children.length ? children.map(child => partXml(child, relOf)) : utils.xmlEncode(text);
  return element(tag, {...more, ...attributes}, inside);
};

module.exports = {partsOf, partXml};
