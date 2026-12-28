// xl/metadata.bin: which formulas fill as many cells as they need, and which cells have a picture. MS-XLSB 2.1.7.34
const {eachRecord} = require('./records');
const {element, HEAD, MAIN} = require('./xml');

// the names of the bits of a type
const FLAGS = [
  'ghostRow',
  'ghostCol',
  'edit',
  'delete',
  'copy',
  'pasteAll',
  'pasteFormulas',
  'pasteValues',
  'pasteFormats',
  'pasteComments',
  'pasteDataValidation',
  'pasteBorders',
  'pasteColWidths',
  'pasteNumberFormats',
  'merge',
  'splitFirst',
  'splitAll',
  'rowColShift',
  'clearAll',
  'clearFormats',
  'clearContents',
  'clearComments',
  'assign',
];
const COERCE = 28;

const DYNAMIC = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';
const RICH = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';

const readMetadata = (bytes, onLost) => {
  const types = [];
  const futures = [];
  const blocks = {};
  let isCell = false;
  let extensions = [];
  eachRecord(bytes, (type, fields) => {
    switch (type) {
      case 335: {
        const [flags, minSupportedVersion] = [fields.u32(), fields.u32()];
        types.push({name: fields.text(), minSupportedVersion, flags});
        break;
      }
      case 339:
        fields.u32();
        futures.push({name: fields.text(), list: []});
        break;
      case 52:
        extensions = [];
        break;
      case 53:
        if (futures.length)
          futures[futures.length - 1].list.push(
            element('bk', undefined, element('extLst', undefined, extensions))
          );
        break;
      case 4097: {
        const flags = fields.left >= 2 ? fields.u16() : 1;
        const properties = element('xda:dynamicArrayProperties', {
          fDynamic: flags & 1,
          fCollapsed: (flags >> 1) & 1,
        });
        extensions.push(`<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">${properties}</ext>`);
        break;
      }
      case 5002:
        fields.u32();
        extensions.push(
          `<ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}">${element('xlrd:rvb', {
            i: fields.u32(),
          })}</ext>`
        );
        break;
      case 337:
        fields.u32();
        isCell = !!fields.u32();
        blocks[isCell] = [];
        break;
      case 51: {
        const items = [];
        for (let left = fields.count(8); left > 0; left--) {
          const [t, v] = [fields.u32(), fields.u32()];
          if (isCell && types[t - 1]) types[t - 1].isOfCells = true;
          items.push(element('rc', {t, v}));
        }
        if (blocks[isCell]) blocks[isCell].push(element('bk', undefined, items));
        break;
      }
      // the values of an OLAP cube
      case 372:
        onLost('cubes');
        break;
      default:
    }
  });
  const list = (tag, items) =>
    items && items.length > 0 && element(tag, {count: items.length}, items);
  const typeXml = ({name, minSupportedVersion, flags, isOfCells}) => {
    const attributes = {name, minSupportedVersion};
    FLAGS.forEach((flag, i) => {
      if ((flags >>> i) & 1) attributes[flag] = 1;
    });
    if ((flags >>> COERCE) & 1) attributes.coerce = 1;
    if (isOfCells) attributes.cellMeta = 1;
    return element('metadataType', attributes);
  };
  return (
    HEAD +
    element(
      'metadata',
      {xmlns: MAIN, 'xmlns:xda': DYNAMIC, 'xmlns:xlrd': RICH},
      list('metadataTypes', types.map(typeXml)),
      futures.map(
        ({name, list: items}) =>
          items.length > 0 && element('futureMetadata', {name, count: items.length}, items)
      ),
      list('cellMetadata', blocks.true),
      list('valueMetadata', blocks.false)
    )
  );
};

module.exports = {readMetadata};
