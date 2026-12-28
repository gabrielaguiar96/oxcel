// The formats that others find by their position in styles.xml, the `dxf`s. Tables, filters and pivot
// tables of a file use them, so the list of the file stays as it is, and new ones come after it
const Hidden = require('../../utils/hidden');
const lazy = require('../../utils/lazy')({
  Xml: () => require('./xml'),
});

// one that is in two forms. See styles-xform.js, which may take the first form too
const fallbackOf = (text, node) => {
  const branch = lazy.Xml.innerOf(text, node).find(({local}) => local === 'Fallback');
  return (branch && lazy.Xml.innerOf(text, branch)[0]) || node;
};

const dxfsOf = (text, main) => {
  const root = lazy.Xml.rootOf(text);
  const list = root && lazy.Xml.innerOf(text, root).find(({local}) => local === 'dxfs');
  if (!list) return [];
  const scope = lazy.Xml.scopeOf(list.attributes, lazy.Xml.scopeOf(root.attributes));
  // a file may have the same one for each rule
  const known = new Map();
  const xmlOf = node => {
    const own = text.slice(node.start, node.end);
    let xml = known.get(own);
    if (xml === undefined) {
      const attributes = lazy.Xml.alone(own, node, scope, main);
      xml = lazy.Xml.tagOf(node.name, attributes, node.isEmpty ? '' : text.slice(node.open, node.close));
      known.set(own, xml);
    }
    return xml;
  };
  return lazy.Xml.innerOf(text, list)
    .map(node => (node.local === 'AlternateContent' ? fallbackOf(text, node) : node))
    .filter(({local}) => local === 'dxf')
    .map(xmlOf);
};

// the same text for the same format
const dxfKey = ({font, numFmt, fill, alignment, border, protection}) =>
  JSON.stringify([font, (numFmt && numFmt.formatCode) || numFmt, fill, alignment, border, protection]);

// ExcelJS has no place for a format that takes something away, like the bold of a cell. So a style
// knows where it comes from, for as long as nobody changes it: the item in the list of its file, or
// `{exact}`, a model that says all of it
const origins = new Hidden('origin');
const setOrigin = (style, origin) => origins.set(style, {origin, key: dxfKey(style)});
const originOf = style => {
  const {origin, key} = origins.get(style) || {};
  return origin && dxfKey(style) === key ? origin : undefined;
};

module.exports = {dxfsOf, dxfKey, setOrigin, originOf};
