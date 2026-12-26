// The names of the elements as ExcelJS knows them. A file may use any prefix for a namespace: some
// programs write <x:row> and not <row>. Only the root is asked: what declares them elsewhere is for
// extensions.
const OFFICE = 'http://schemas.openxmlformats.org/';
const STRICT = 'http://purl.oclc.org/ooxml/';

const PREFIXES = new Map([
  [`${OFFICE}spreadsheetml/2006/main`, ''],
  [`${STRICT}spreadsheetml/main`, ''],
  [`${OFFICE}officeDocument/2006/extended-properties`, ''],
  [`${STRICT}officeDocument/extendedProperties`, ''],
  [`${OFFICE}officeDocument/2006/docPropsVTypes`, 'vt:'],
  [`${STRICT}officeDocument/docPropsVTypes`, 'vt:'],
  [`${OFFICE}package/2006/relationships`, ''],
  [`${OFFICE}package/2006/metadata/core-properties`, 'cp:'],
  ['http://purl.org/dc/elements/1.1/', 'dc:'],
  ['http://purl.org/dc/terms/', 'dcterms:'],
]);

// {prefix in the file: prefix in ExcelJS}, or null if they are the same
const prefixesOf = ({attributes}) => {
  const prefixes = new Map();
  Object.keys(attributes).forEach(name => {
    if (name !== 'xmlns' && !name.startsWith('xmlns:')) return;
    const known = PREFIXES.get(attributes[name]);
    const prefix = name === 'xmlns' ? '' : `${name.slice(6)}:`;
    if (known !== undefined && known !== prefix) prefixes.set(prefix, known);
  });
  return prefixes.size ? prefixes : null;
};

// One for each file: gives the elements of a parser with the names that ExcelJS knows
class Namespaces {
  constructor() {
    this.prefixes = undefined;
  }

  // The node itself belongs to the parser, that looks for its name at the end of the element
  node(node) {
    if (this.prefixes === undefined) this.prefixes = prefixesOf(node);
    if (!this.prefixes) return node;
    const at = node.name.indexOf(':') + 1;
    const known = this.prefixes.get(node.name.slice(0, at));
    return known === undefined ? node : {...node, name: known + node.name.slice(at)};
  }
}

module.exports = Namespaces;
