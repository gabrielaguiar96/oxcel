// The formats that others find by their position in styles.xml, the `dxf`s. Tables, filters and pivot
// tables of a file use them, so the list of the file stays as it is, and new ones come after it
const {rootOf, innerOf, tagOf, scopeOf, alone} = require('./xml');

const dxfsOf = (text, main) => {
  const root = rootOf(text);
  const list = root && innerOf(text, root).find(({local}) => local === 'dxfs');
  if (!list) return [];
  const scope = scopeOf(list.attributes, scopeOf(root.attributes));
  return innerOf(text, list)
    .filter(({local}) => local === 'dxf')
    .map(node =>
      tagOf(
        node.name,
        alone(text.slice(node.start, node.end), node, scope, main),
        node.isEmpty ? '' : text.slice(node.open, node.close)
      )
    );
};

// the same text for the same format
const dxfKey = ({font, numFmt, fill, alignment, border, protection}) =>
  JSON.stringify([font, (numFmt && numFmt.formatCode) || numFmt, fill, alignment, border, protection]);

module.exports = {dxfsOf, dxfKey};
