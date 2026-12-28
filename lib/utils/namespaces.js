// The names of the elements as ExcelJS knows them. A file may use any prefix for a namespace: some
// programs write <x:row> and not <row>. Only the root is asked: what declares them elsewhere is for
// extensions, but for an element that declares its own prefix.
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

// <d:author xmlns:d="...">, as the SDK of Microsoft writes at times: a prefix for this element only
let ownPrefix;
const hasOwn = text => {
  ownPrefix = ownPrefix || new RegExp(`xmlns:[^\\s=]{1,99}\\s{0,9}=\\s{0,9}["'](?:${[...PREFIXES.keys()].join('|')})["']`);
  return ownPrefix.test(text);
};
const LONGEST = 200;

// One for each file: gives the elements of a parser with the names that ExcelJS knows
class Namespaces {
  constructor() {
    this.prefixes = undefined;
    this.hasOwn = false;
    // if all the names are as ExcelJS knows them
    this.isUsual = false;
    this.last = undefined;
  }

  // To call for each piece of the text before the parser gets it. Only a file that has such elements needs a
  // look at each name
  look(text) {
    if (this.hasOwn) return;
    let at = 0;
    if (this.last === undefined) {
      const root = text.startsWith('<?') ? text.indexOf('<', 2) : 0;
      // a drawing declares others in each of its pictures, and never one of these
      if (text.startsWith('<xdr:', root)) return;
      // not the root, that has most of them
      at = text.indexOf('>', root);
    } else if (hasOwn(this.last + text.slice(0, LONGEST))) {
      this._findOwn();
    }
    this.last = text.slice(-LONGEST);
    at = text.indexOf('xmlns:', at);
    if (at >= 0 && hasOwn(text.slice(at))) this._findOwn();
  }

  _findOwn() {
    this.hasOwn = true;
    this.isUsual = false;
  }

  // The node itself belongs to the parser, that looks for its name at the end of the element
  node(node) {
    // the rest is not here: the fast code of who calls this is a lot longer with it
    return this.isUsual ? node : this._rename(node);
  }

  _rename(node) {
    if (this.prefixes === undefined) this.prefixes = prefixesOf(node);
    this.isUsual = !this.prefixes && !this.hasOwn;
    if (this.isUsual) return node;
    const at = node.name.indexOf(':') + 1;
    const own = this.hasOwn && at && PREFIXES.get(node.attributes[`xmlns:${node.name.slice(0, at - 1)}`]);
    if (typeof own === 'string') return {...node, name: own + node.name.slice(at)};
    if (!this.prefixes) return node;
    const known = this.prefixes.get(node.name.slice(0, at));
    return known === undefined ? node : {...node, name: known + node.name.slice(at)};
  }
}

module.exports = Namespaces;
