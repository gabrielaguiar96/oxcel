// xl/metadata.xml says more about a cell than its value: that its formula is a dynamic array
// (dynamic-arrays.js), or that it shows a picture (cell-pictures.js). A cell has a number that
// is a place in a list there, and the first one is 1. All that oxcel writes in this part is here.
const PART = 'xl/metadata.xml';
const FLAGS = 'copy pasteAll pasteValues merge splitFirst rowColShift clearFormats clearComments assign coerce';

const each = (list, render) => list.map(render).join('');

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
    each(lists, ({name, flags = ''}) => {
      const all = `${FLAGS} ${flags}`.trim().split(' ');
      return `<metadataType name="${name}" minSupportedVersion="120000"${each(all, flag => ` ${flag}="1"`)}/>`;
    }),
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

module.exports = {PART, toXml};
