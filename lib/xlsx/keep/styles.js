// The formats that others find by their position in styles.xml, the `dxf`s. Tables, filters and pivot
// tables of a file use them, so the list of the file stays as it is, and new ones come after it
const lazy = require('../../utils/lazy')({
  Xml: () => require('./xml'),
});

const dxfsOf = (text, main) => {
  const root = lazy.Xml.rootOf(text);
  const list = root && lazy.Xml.innerOf(text, root).find(({local}) => local === 'dxfs');
  if (!list) return [];
  const scope = lazy.Xml.scopeOf(list.attributes, lazy.Xml.scopeOf(root.attributes));
  return lazy.Xml.innerOf(text, list)
    .filter(({local}) => local === 'dxf')
    .map(node =>
      lazy.Xml.tagOf(
        node.name,
        lazy.Xml.alone(text.slice(node.start, node.end), node, scope, main),
        node.isEmpty ? '' : text.slice(node.open, node.close)
      )
    );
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
