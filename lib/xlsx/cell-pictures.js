// The pictures that are in a cell and not over it ("Place in Cell" of Excel). The cell has an error,
// for programs that do not know them, and `vm`, a number that leads to the picture:
//
//   vm -> valueMetadata -> futureMetadata (metadata.xml) -> rv (rdrichvalue.xml, whose fields are in
//   rdrichvaluestructure.xml) -> rel (richValueRel.xml) -> medium
//
// Here the value of such a cell is {error: '#VALUE!', imageId, altText}. Other rich values, like
// those of stocks, are not read.
const utils = require('../utils/utils');
const RelType = require('./rel-type');
const {Package, scan, resolveTarget} = require('./preserve-read');

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RICH_DATA = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const RICH_VALUE = 'XLRICHVALUE';
const LOCAL_IMAGE = '_localImage';
const IMAGE_KEY = '_rvRel:LocalImageIdentifier';

const valueOf = (attributes, name) => (attributes[name] ? attributes[name].value : undefined);

// =========================================================================
// Read

// the media of richValueRel.xml, in its order
const readMedia = async (pack, name, {mediaIndex}) => {
  const ids = [];
  scan(await pack.text(name), ({local, attributes}) => {
    if (local !== 'rel') return;
    const id = Object.values(attributes).find(attribute => attribute.uri === RELATIONSHIPS && attribute.local === 'id');
    ids.push(id && id.value);
  });
  const targets = new Map(((await pack.relsOf(name)) || []).map(({Id, Target, TargetMode}) => [Id, TargetMode ? '' : Target]));
  return ids.map(id => {
    const [, file] = /^xl\/media\/([^/]+)$/.exec(resolveTarget(name, targets.get(id) || '') || '') || [];
    return file === undefined ? undefined : mediaIndex[file];
  });
};

// for each structure that is a picture, where its fields are
const readStructures = xml => {
  const structures = [];
  scan(xml, ({local, attributes}) => {
    if (local === 's') structures.push({type: valueOf(attributes, 't'), keys: []});
    else if (local === 'k' && structures.length) structures[structures.length - 1].keys.push(valueOf(attributes, 'n'));
  });
  return structures.map(({type, keys}) =>
    type === LOCAL_IMAGE ? {image: keys.indexOf(IMAGE_KEY), text: keys.indexOf('Text')} : undefined
  );
};

// the picture of each rich value, or undefined
const readValues = (xml, structures, media) => {
  const pictures = [];
  let structure;
  let fields;
  let text;
  scan(
    xml,
    ({local, attributes}) => {
      if (local === 'rv') {
        structure = structures[valueOf(attributes, 's')];
        fields = [];
      } else if (local === 'v') {
        text = '';
      }
    },
    {
      text(more) {
        if (structure && text !== undefined) text += more;
      },
      closetag({local}) {
        if (local === 'v' && fields) {
          fields.push(text);
          text = undefined;
        } else if (local === 'rv') {
          const imageId = structure && media[fields[structure.image]];
          pictures.push(imageId === undefined ? undefined : {imageId, altText: fields[structure.text]});
        }
      },
    }
  );
  return pictures;
};

// the picture of each `vm`. The first is 1
const readMetadata = (xml, pictures) => {
  const types = [];
  const future = [];
  const values = [undefined];
  let parent;
  let hasValue = false;
  scan(xml, ({local, attributes}) => {
    if (local === 'metadataType') types.push(valueOf(attributes, 'name'));
    else if (local === 'futureMetadata') parent = valueOf(attributes, 'name') === RICH_VALUE ? 'future' : undefined;
    else if (local === 'cellMetadata') parent = undefined;
    else if (local === 'valueMetadata') parent = 'values';
    else if (local === 'bk' && parent) {
      hasValue = false;
      (parent === 'values' ? values : future).push(undefined);
    } else if (local === 'rvb' && parent === 'future' && future.length) {
      future[future.length - 1] = pictures[valueOf(attributes, 'i')];
    } else if (local === 'rc' && parent === 'values' && !hasValue && types[valueOf(attributes, 't') - 1] === RICH_VALUE) {
      hasValue = true;
      values[values.length - 1] = future[valueOf(attributes, 'v')];
    }
  });
  return values;
};

const VM = Buffer.from(' vm=');
const MAX_BEFORE = 300; // the other attributes of a cell are short

// Calls back for each cell with a `vm`. Looks at the bytes: few cells of a large sheet have one
const eachRichCell = (data, callback) => {
  let at = data.indexOf(VM);
  while (at >= 0) {
    const from = Math.max(0, at - MAX_BEFORE);
    const start = data.subarray(from, at).lastIndexOf('<');
    const end = data.indexOf('>', at);
    if (end < 0) return;
    if (start >= 0 && end - at < MAX_BEFORE) {
      const tag = data.toString('latin1', from + start, end);
      const [, address] = /^<(?:[\w.-]+:)?c\s(?:[^>]*\s)?r=["']([A-Z]{1,3}[1-9]\d{0,6})["']/.exec(tag) || [];
      const [, vm] = /\svm=["'](\d{1,10})["']/.exec(tag) || [];
      if (address && vm) callback(address, +vm);
    }
    at = data.indexOf(VM, end);
  }
};

// [{worksheet, address, picture: {imageId, altText}}] for a model with all the parts parsed, before
// it is reconciled
const readCellPictures = async (model, names, getData) => {
  if (!(model.workbookRels || []).some(({Type}) => Type === RelType.RichValue)) return [];
  const book = 'xl/workbook.xml';
  const pack = new Package(names, getData, model);
  const partOf = type => {
    const {Target} = model.workbookRels.find(({Type}) => Type === type) || {};
    return Target && pack.find(resolveTarget(book, Target));
  };
  const [metadata, values, structures, rels] = [
    RelType.SheetMetadata,
    RelType.RichValue,
    RelType.RichValueStructure,
    RelType.RichValueRel,
  ].map(partOf);
  if (!metadata || !values || !structures || !rels) return [];

  const media = await readMedia(pack, rels, model);
  const pictures = readMetadata(
    await pack.text(metadata),
    readValues(await pack.text(values), readStructures(await pack.text(structures)), media)
  );
  const cells = [];
  if (!pictures.some(Boolean)) return cells;
  for (const worksheet of model.worksheets) {
    const name = pack.find(`xl/worksheets/sheet${worksheet.sheetNo}.xml`);
    if (name) {
      // eslint-disable-next-line no-await-in-loop
      eachRichCell(await getData(name), (address, vm) => {
        if (pictures[vm]) cells.push({worksheet, address, picture: pictures[vm]});
      });
    }
  }
  return cells;
};

// Gives the cells of the workbook the pictures that `readCellPictures` found
const setCellPictures = (workbook, cells) => {
  cells.forEach(({worksheet: {id}, address, picture: {imageId, altText}}) => {
    const worksheet = id === undefined ? undefined : workbook.getWorksheet(id);
    const cell = worksheet && worksheet.findCell(address);
    const {error} = (cell && cell.value) || {};
    if (!error) return;
    const value = {error, imageId};
    if (altText) value.altText = altText;
    // a sheet can go to another workbook, where this id is that of another picture
    Object.defineProperty(value, 'medium', {value: workbook.media[imageId], enumerable: false});
    cell.value = value;
  });
};

// =========================================================================
// Write
/* eslint-disable max-len */

const TYPES_INFO = `${HEAD}<rvTypesInfo xmlns="${RICH_DATA}2" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="${MAIN}"><global><keyFlags>${[
  '_Self',
  '_DisplayString',
  '_Flags',
  '_Format',
  '_SubLabel',
  '_Attribution',
  '_Icon',
  '_Display',
  '_CanonicalPropertyNames',
  '_ClassificationId',
]
  .map(name => {
    const flags = name === '_Self' ? ['ExcludeFromFile', 'ExcludeFromCalcComparison'] : ['ExcludeFromCalcComparison'];
    return `<key name="${name}">${flags.map(flag => `<flag name="${flag}" value="1"/>`).join('')}</key>`;
  })
  .join('')}</keyFlags></global></rvTypesInfo>`;

// two structures: a picture without an alternative text, and one with it
const STRUCTURES = `${HEAD}<rvStructures xmlns="${RICH_DATA}" count="2">${['', '<k n="Text" t="s"/>']
  .map(text => `<s t="${LOCAL_IMAGE}"><k n="${IMAGE_KEY}" t="i"/><k n="CalcOrigin" t="i"/>${text}</s>`)
  .join('')}</rvStructures>`;

const METADATA_TYPE = `<metadataType name="${RICH_VALUE}" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>`;

const contentType = name => `application/vnd.ms-excel.${name}+xml`;

// The pictures in the cells of a workbook that is written
class CellPictures {
  constructor(media) {
    this.media = media;
    this.pictures = []; // {imageId, altText}
    this._vms = new Map();
  }

  // The `vm` for the value of a cell, or undefined if it has no picture
  add({imageId, altText, medium}) {
    if (imageId === undefined) return undefined;
    const id = medium && this.media[imageId] !== medium ? this.media.indexOf(medium) : +imageId;
    if (!this.media[id]) return undefined;
    const text = altText ? String(altText) : '';
    const key = `${id}:${text}`;
    if (!this._vms.has(key)) this._vms.set(key, this.pictures.push({imageId: id, altText: text}));
    return this._vms.get(key);
  }

  get metadata() {
    const {length} = this.pictures;
    const each = render => this.pictures.map((_, i) => render(i)).join('');
    return `${HEAD}<metadata xmlns="${MAIN}" xmlns:xlrd="${RICH_DATA}"><metadataTypes count="1">${METADATA_TYPE}</metadataTypes><futureMetadata name="${RICH_VALUE}" count="${length}">${each(
      i => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`
    )}</futureMetadata><valueMetadata count="${length}">${each(i => `<bk><rc t="1" v="${i}"/></bk>`)}</valueMetadata></metadata>`;
  }

  // Adds the parts to a model whose cells are prepared
  addTo(model) {
    const {pictures, media} = this;
    if (!pictures.length) return;
    const ids = [...new Set(pictures.map(({imageId}) => imageId))];
    const values = pictures.map(({imageId, altText}) => {
      const text = altText ? `<v>${utils.xmlEncode(altText)}</v>` : '';
      return `<rv s="${altText ? 1 : 0}"><v>${ids.indexOf(imageId)}</v><v>5</v>${text}</rv>`;
    });
    const parts = [
      {
        type: RelType.SheetMetadata,
        name: 'metadata.xml',
        contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
        data: this.metadata,
      },
      {
        type: RelType.RichValueRel,
        name: 'richData/richValueRel.xml',
        contentType: contentType('richvaluerel'),
        data: `${HEAD}<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${RELATIONSHIPS}">${ids
          .map((_, i) => `<rel r:id="rId${i + 1}"/>`)
          .join('')}</richValueRels>`,
        rels: ids.map((id, i) => ({
          Id: `rId${i + 1}`,
          Type: RelType.Image,
          Target: `../media/${media[id].name}.${media[id].extension}`,
        })),
      },
      {
        type: RelType.RichValue,
        name: 'richData/rdrichvalue.xml',
        contentType: contentType('rdrichvalue'),
        data: `${HEAD}<rvData xmlns="${RICH_DATA}" count="${values.length}">${values.join('')}</rvData>`,
      },
      {
        type: RelType.RichValueStructure,
        name: 'richData/rdrichvaluestructure.xml',
        contentType: contentType('rdrichvaluestructure'),
        data: STRUCTURES,
      },
      {
        type: RelType.RichValueTypes,
        name: 'richData/rdRichValueTypes.xml',
        contentType: contentType('rdrichvaluetypes'),
        data: TYPES_INFO,
      },
    ];
    model.preservedParts = (model.preservedParts || []).concat(
      parts.map(({name, contentType: type, data, rels = []}) => ({name: `xl/${name}`, contentType: type, data, rels}))
    );
    model.preservedRels = (model.preservedRels || []).concat(parts.map(({type, name}) => ({Type: type, Target: name})));
  }
}

module.exports = {CellPictures, readCellPictures, setCellPictures};
