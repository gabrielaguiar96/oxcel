// xl/metadata.xml says more about a cell than its value: that its formula is a dynamic array
// (dynamic-arrays.js), or that it shows a picture (cell-pictures.js). A cell has a number that
// is a place in a list there, and the first one is 1. All that oxcel writes in this part is here.
const {rootOf, innerOf, tagOf} = require('./keep/xml');

const PART = 'xl/metadata.xml';
const FLAGS = 'copy pasteAll pasteValues merge splitFirst rowColShift clearFormats clearComments assign coerce';

const each = (list, render) => list.map(render).join('');

const typeXml = ({name, flags = ''}) => {
  const all = `${FLAGS} ${flags}`.trim().split(' ');
  return `<metadataType name="${name}" minSupportedVersion="120000"${each(all, flag => ` ${flag}="1"`)}/>`;
};

// `lists`: [{name, kind, flags, xmlns, blocks}]. `kind` is cellMetadata, for the attribute `cm` of the
// cells, or valueMetadata, for `vm`. There is one list of each kind, and number n is `blocks[n - 1]`
const toXml = lists => {
  const cells = kind =>
    each(lists, (list, type) =>
      list.kind === kind
        ? `<${kind} count="${list.blocks.length}">${each(
            list.blocks,
            (_, i) => `<bk><rc t="${type + 1}" v="${i}"/></bk>`
          )}</${kind}>`
        : ''
    );
  return [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
    each(lists, ({xmlns}) => ` ${xmlns}`),
    `><metadataTypes count="${lists.length}">`,
    each(lists, typeXml),
    '</metadataTypes>',
    each(
      lists,
      ({name, blocks}) =>
        `<futureMetadata name="${name}" count="${blocks.length}">${each(
          blocks,
          block => `<bk><extLst>${block}</extLst></bk>`
        )}</futureMetadata>`
    ),
    cells('cellMetadata'),
    cells('valueMetadata'),
    '</metadata>',
  ].join('');
};

const ORDER = 'metadataTypes metadataStrings mdxMetadata futureMetadata cellMetadata valueMetadata extLst'.split(' ');

// The metadata that came with a file, which can have more than oxcel knows. New lists go behind the others
class KeptMetadata {
  constructor(xml) {
    this.xml = xml;
    const root = rootOf(xml);
    this.root = root;
    // another prefix is not worth the trouble: Excel has none
    this.isOpen = !!root && !root.isEmpty && root.name === 'metadata';
    this.lists = this.isOpen
      ? innerOf(xml, root).map(node => ({
          name: node.name,
          attributes: node.attributes,
          content: node.isEmpty ? '' : xml.slice(node.open, node.close),
          count: innerOf(xml, node).length,
        }))
      : [];
    const types = this._list('metadataTypes');
    if (!types) this.isOpen = false;
    this.types = types ? innerOf(`<x>${types.content}</x>`, {open: 3, close: 3 + types.content.length}) : [];
    this.types = this.types.map(({attributes}) => attributes.get('name'));
    this.isChanged = false;
  }

  _list(tag, name) {
    return this.lists.find(list => list.name === tag && (!name || list.attributes.get('name') === name));
  }

  has(name) {
    return this.types.includes(name);
  }

  // how many numbers there are of a kind
  countOf(kind) {
    return (this._list(kind) || {count: 0}).count;
  }

  _addTo(tag, name, content, count) {
    let list = this._list(tag, name);
    if (!list) {
      list = {name: tag, attributes: new Map(name ? [['name', name]] : []), content: '', count: 0};
      let at = this.lists.length;
      while (at > 0 && ORDER.indexOf(this.lists[at - 1].name) > ORDER.indexOf(tag)) at--;
      this.lists.splice(at, 0, list);
    }
    const before = list.count;
    list.content += content;
    list.count += count;
    list.attributes.set('count', String(list.count));
    return before;
  }

  // Gives the number of the first block of a list, see toXml. Undefined if there is no place for it
  add({name, kind, flags, xmlns, blocks}) {
    if (!this.isOpen) return undefined;
    if (!this.has(name)) {
      this._addTo('metadataTypes', undefined, typeXml({name, flags}), 1);
      this.types.push(name);
    }
    const type = this.types.indexOf(name) + 1;
    const xml = each(blocks, block => `<bk ${xmlns}><extLst>${block}</extLst></bk>`);
    const from = this._addTo('futureMetadata', name, xml, blocks.length);
    const cells = each(blocks, (_, i) => `<bk><rc t="${type}" v="${from + i}"/></bk>`);
    const first = this._addTo(kind, undefined, cells, blocks.length) + 1;
    const content = each(this.lists, list => tagOf(list.name, list.attributes, list.content));
    this.xml = this.xml.slice(0, this.root.open) + content + this.xml.slice(this.root.close);
    this.root = rootOf(this.xml);
    this.isChanged = true;
    return first;
  }
}

module.exports = {PART, toXml, KeptMetadata};
