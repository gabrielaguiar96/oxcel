// The formats that others find by their position in styles.xml, the `dxf`s. Tables, filters and pivot
// tables of a file use them, so the list of the file stays as it is, and new ones come after it
const lazy = require('../../utils/lazy')({
  Xml: () => require('./xml'),
});

const dxfsOf = (text, main) => {
  const root = lazy.Xml.rootOf(text);
  const list = root && lazy.Xml.innerOf(text, root).find(({local}) => local === 'dxfs');
  if (!list) return [];
  const found = [];
  const search = (parent, outer, depth) => {
    const scope = lazy.Xml.scopeOf(parent.attributes, outer);
    // a file may have the same one for each rule
    const known = new Map();
    lazy.Xml.innerOf(text, parent).forEach(node => {
      if (node.local === 'dxf') {
        const own = text.slice(node.start, node.end);
        let xml = known.get(own);
        if (xml === undefined) {
          const attributes = lazy.Xml.alone(own, node, scope, main);
          xml = lazy.Xml.tagOf(node.name, attributes, node.isEmpty ? '' : text.slice(node.open, node.close));
          known.set(own, xml);
        }
        found.push(xml);
      } else if ((node.local === 'AlternateContent' || node.local === 'Fallback') && !node.isEmpty && depth < 5) {
        // See CHOICES in styles-xform.js
        search(node, scope, depth + 1);
      }
    });
  };
  search(list, lazy.Xml.scopeOf(root.attributes), 0);
  return found;
};

// the same text for the same format
const dxfKey = ({font, numFmt, fill, alignment, border, protection}) =>
  JSON.stringify([font, (numFmt && numFmt.formatCode) || numFmt, fill, alignment, border, protection]);

// ExcelJS has no place for a format that takes something away, like the bold of a cell. So a style
// knows where it comes from, for as long as nobody changes it: the item in the list of its file, or
// `{exact}`, a model that says all of it
const origins = new WeakMap();
const setOrigin = (style, origin) => origins.set(style, {origin, key: dxfKey(style)});
const originOf = style => {
  const {origin, key} = origins.get(style) || {};
  return origin && dxfKey(style) === key ? origin : undefined;
};

module.exports = {dxfsOf, dxfKey, setOrigin, originOf};
