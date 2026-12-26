// Formulas that fill as many cells as they need, like FILTER and SORT. In the file they are array
// formulas, and a number of the cell (`cm`) says that they are dynamic: it is a place in a list of
// xl/metadata.xml. Without it Excel shows {=FILTER(...)}, that fills only the cells of last time.
const {SaxesParser} = require('saxes');
const {rootOf, innerOf, tagOf} = require('./keep/xml');

const NAME = 'XLDAPR';
const XDA = 'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"';

// the only list that oxcel writes: number 1 is a dynamic array
const YES = 'copy pasteAll pasteValues merge splitFirst rowColShift clearFormats clearComments assign coerce cellMeta';
const XML = [
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',
  '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
  ` ${XDA}>`,
  `<metadataTypes count="1"><metadataType name="${NAME}" minSupportedVersion="120000"`,
  ...YES.split(' ').map(name => ` ${name}="1"`),
  '/></metadataTypes>',
  `<futureMetadata name="${NAME}" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">`,
  '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>',
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>',
].join('');

// The numbers of the cells that are dynamic, as a Set. With XML that is broken nothing is
const readDynamic = xml => {
  const types = [];
  const blocks = []; // of each <bk> of XLDAPR: true if it is dynamic
  const cells = []; // of each <bk> of the cells: its place in `blocks`
  let list;
  let isGood = true;
  const parser = new SaxesParser();
  parser.on('error', () => (isGood = false));
  parser.on('opentag', ({name, attributes}) => {
    switch (name.replace(/^.*:/, '')) {
      case 'metadataType':
        types.push(attributes.name);
        break;
      case 'futureMetadata':
        list = attributes.name === NAME ? blocks : undefined;
        break;
      case 'cellMetadata':
        list = cells;
        break;
      case 'valueMetadata':
        list = undefined;
        break;
      case 'bk':
        if (list) list.push(undefined);
        break;
      case 'dynamicArrayProperties':
        if (list === blocks) blocks[blocks.length - 1] = /^(1|true)$/.test(attributes.fDynamic);
        break;
      case 'rc':
        if (list === cells && types[attributes.t - 1] === NAME) cells[cells.length - 1] = +attributes.v;
        break;
      default:
        break;
    }
  });
  parser.write(xml).close();
  const dynamic = new Set();
  if (isGood) {
    cells.forEach((block, i) => {
      if (blocks[block]) dynamic.add(i + 1);
    });
  }
  return dynamic;
};

// The metadata of a file (for example of pictures in cells) with a dynamic array in it:
// {number, xml}. `xml` is undefined if there was one. There is no number if it cannot have one
const addDynamic = xml => {
  const [known] = readDynamic(xml);
  if (known) return {number: known};
  const root = rootOf(xml);
  const lists = root && !root.isEmpty ? innerOf(xml, root) : [];
  const find = tag => lists.find(({name}) => name === tag);
  const types = find('metadataTypes');
  // another program writes it in another way
  if (!types || types.isEmpty || root.name !== 'metadata' || xml.includes(`"${NAME}"`)) return {};

  const more = (list, text) => {
    const count = innerOf(xml, list).length + 1;
    const attributes = new Map(list.attributes).set('count', count);
    return {count, xml: tagOf(list.name, attributes, xml.slice(list.open, list.close) + text)};
  };
  const pick = tag => XML.slice(XML.indexOf(`<${tag}`), XML.indexOf(`</${tag}>`)).replace(/^[^>]*>/, '');
  const type = more(types, pick('metadataTypes'));
  const blocks = pick('futureMetadata').replace('xda:dynamicArrayProperties', `$& ${XDA}`);
  const future = `<futureMetadata name="${NAME}" count="1">${blocks}</futureMetadata>`;
  const block = `<bk><rc t="${type.count}" v="0"/></bk>`;
  const own = find('cellMetadata');
  const cells =
    own && !own.isEmpty ? more(own, block) : {count: 1, xml: `<cellMetadata count="1">${block}</cellMetadata>`};
  const before = lists.filter(
    ({name}) => name === 'metadataStrings' || name === 'mdxMetadata' || name === 'futureMetadata'
  );
  const after = lists.filter(list => list !== types && list !== own && !before.includes(list));
  const textOf = list => xml.slice(list.start, list.end);
  const result = [
    xml.slice(0, root.open),
    type.xml,
    ...before.map(textOf),
    future,
    cells.xml,
    ...after.map(textOf),
    xml.slice(root.close),
  ].join('');
  return readDynamic(result).has(cells.count) ? {number: cells.count, xml: result} : {};
};

// The dynamic arrays of a file that is written. `isUsed` is true if it needs the list that oxcel
// writes. `kept` is the list that came with the file, which has other things too
class DynamicArrays {
  constructor(kept) {
    this.isUsed = false;
    this.kept = kept;
  }

  // the number for a cell, or undefined
  use() {
    if (this.kept === undefined) {
      this.isUsed = true;
      return 1;
    }
    if (!this.found) this.found = addDynamic(this.kept);
    return this.found.number;
  }
}

module.exports = {PART: 'xl/metadata.xml', XML, readDynamic, DynamicArrays};
