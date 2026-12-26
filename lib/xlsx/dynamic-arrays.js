// Formulas that fill as many cells as they need, like FILTER and SORT. In the file they are array
// formulas, and a number of the cell (`cm`) says that they are dynamic: it is a place in a list of
// xl/metadata.xml. Without it Excel shows {=FILTER(...)}, that fills only the cells of last time.
const {SaxesParser} = require('saxes');

const NAME = 'XLDAPR';

// the only one that oxcel writes: number 1 is a dynamic array. See metadata.js
const DYNAMIC_ARRAYS = {
  name: NAME,
  kind: 'cellMetadata',
  flags: 'cellMeta',
  xmlns: 'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"',
  blocks: [
    [
      '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">',
      '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext>',
    ].join(''),
  ],
};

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

module.exports = {DYNAMIC_ARRAYS, readDynamic};
