// The pictures that are in a cell and not over it ("Place in Cell" of Excel). The cell has an error,
// for programs that do not know them, and `vm`, a number that leads to the picture:
//
//   vm -> valueMetadata -> futureMetadata (metadata.xml) -> rv (rdrichvalue.xml, whose fields are in
//   rdrichvaluestructure.xml) -> rel (richValueRel.xml) -> medium
//
// Here the value of such a cell is {error: '#VALUE!', imageId, altText}. Other rich values, like
// those of stocks, are not read.
const lazy = require('../utils/lazy')({
  utils: () => require('../utils/utils'),
  RelType: () => require('./rel-type'),
  PreserveRead: () => require('./preserve-read'),
  KeptList: () => require('./keep/kept-list'),
});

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
  lazy.PreserveRead.scan(await pack.text(name), ({local, attributes}) => {
    if (local !== 'rel') return;
    const id = Object.values(attributes).find(attribute => attribute.uri === RELATIONSHIPS && attribute.local === 'id');
    ids.push(id && id.value);
  });
  const targets = new Map(((await pack.relsOf(name)) || []).map(({Id, Target, TargetMode}) => [Id, TargetMode ? '' : Target]));
  return ids.map(id => {
    const [, file] = /^xl\/media\/([^/]+)$/.exec(lazy.PreserveRead.resolveTarget(name, targets.get(id) || '') || '') || [];
    return file === undefined ? undefined : mediaIndex[file];
  });
};

// for each structure that is a picture, where its fields are
const readStructures = xml => {
  const structures = [];
  lazy.PreserveRead.scan(xml, ({local, attributes}) => {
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
  lazy.PreserveRead.scan(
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
  lazy.PreserveRead.scan(xml, ({local, attributes}) => {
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
  if (!(model.workbookRels || []).some(({Type}) => Type === lazy.RelType.RichValue)) return [];
  const book = 'xl/workbook.xml';
  const pack = new lazy.PreserveRead.Package(names, getData, model);
  const partOf = type => {
    const {Target} = model.workbookRels.find(({Type}) => Type === type) || {};
    return Target && pack.find(lazy.PreserveRead.resolveTarget(book, Target));
  };
  const [metadata, values, structures, rels] = [
    lazy.RelType.SheetMetadata,
    lazy.RelType.RichValue,
    lazy.RelType.RichValueStructure,
    lazy.RelType.RichValueRel,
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

const structure = hasText =>
  `<s t="${LOCAL_IMAGE}"><k n="${IMAGE_KEY}" t="i"/><k n="CalcOrigin" t="i"/>${hasText ? '<k n="Text" t="s"/>' : ''}</s>`;

const contentType = name => `application/vnd.ms-excel.${name}+xml`;

// The new pictures in the cells of a workbook that is written. A cell of a file keeps its number, so
// those of the file are not here. `metadata` and `pictureParts` came with the file, if it had some
class CellPictures {
  constructor(media, {metadata, pictureParts} = {}) {
    this.media = media;
    this.pictures = []; // {imageId, altText}
    this._vms = new Map();
    this.lost = 0;
    // a file with errors only, as #SPILL!, has no part for the media
    if (pictureParts) this.kept = pictureParts.map(part => part && new lazy.KeptList(part));
    // there can be only one of each part, and this file has them in a form that nobody else writes
    this.isClosed =
      (!!metadata && !metadata.isOpen) || (!!this.kept && this.kept.some(list => list && list.root.name.includes(':')));
    this.before = metadata ? metadata.countOf('valueMetadata') : 0;
  }

  // The `vm` for the value of a cell, or undefined if it has no picture
  add({imageId, altText}) {
    const id = +imageId;
    if (imageId === undefined || !this.media[id]) return undefined;
    if (this.isClosed) {
      this.lost++;
      return undefined;
    }
    const text = altText ? String(altText) : '';
    const key = `${id}:${text}`;
    if (!this._vms.has(key)) this._vms.set(key, this.before + this.pictures.push({imageId: id, altText: text}));
    return this._vms.get(key);
  }

  // for metadata.js. `vm` is the number of a block
  get metadata() {
    if (!this.pictures.length) return undefined;
    const [{count: first}] = this.kept || [{count: 0}];
    return {
      name: RICH_VALUE,
      kind: 'valueMetadata',
      xmlns: `xmlns:xlrd="${RICH_DATA}"`,
      blocks: this.pictures.map((_, i) => `<ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${first + i}"/></ext>`),
    };
  }

  // true if the parts are all new
  get isOwn() {
    return this.pictures.length > 0 && !this.kept;
  }

  // true if a new part says what the media are
  get hasNewRels() {
    return this.pictures.length > 0 && !(this.kept && this.kept[2]);
  }

  // The lists of the parts: [{xml, count}] for the values, their structures and the media
  _lists() {
    const {pictures} = this;
    const [, structuresBefore, mediaBefore] = (this.kept || [{}, {}, {}]).map(list => (list && list.count) || 0);
    const ids = [...new Set(pictures.map(({imageId}) => imageId))];
    // with an alternative text and without one, if they are there
    const structures = [...new Set(pictures.map(({altText}) => !!altText))];
    const values = pictures.map(({imageId, altText}) => {
      const text = altText ? `<v>${lazy.utils.xmlEncode(altText)}</v>` : '';
      const [s, image] = [structuresBefore + structures.indexOf(!!altText), mediaBefore + ids.indexOf(imageId)];
      return `<rv s="${s}"><v>${image}</v><v>5</v>${text}</rv>`;
    });
    return {ids, structures: structures.map(structure), values};
  }

  // Puts the new pictures behind those of the file, before its parts are written
  addToKept(plan) {
    if (!this.kept || !this.pictures.length) return;
    const [values, structures, rels] = this.kept;
    const lists = this._lists();
    plan.changed.set(plan.partOf(values.part), values.with(lists.values.join(''), lists.values.length));
    const more = lists.structures.join('');
    plan.changed.set(plan.partOf(structures.part), structures.with(more, lists.structures.length));
    if (!rels) return;
    const own = rels.part.rels || [];
    const taken = new Set(own.map(({Id}) => Id));
    let next = 1;
    const added = lists.ids.map(id => {
      while (taken.has(`rId${next}`)) next++;
      taken.add(`rId${next}`);
      const medium = this.media[id];
      const name = `xl/media/${medium.name}.${medium.extension}`;
      return {Id: `rId${next}`, Type: lazy.RelType.Image, part: {name, contentType: `image/${medium.extension}`, medium}};
    });
    const tags = added.map(({Id}) => `<rel xmlns:r="${RELATIONSHIPS}" r:id="${Id}"/>`).join('');
    plan.changed.set(plan.partOf(rels.part), rels.with(tags, added.length));
    plan.changedRels.set(plan.partOf(rels.part), own.concat(added));
  }

  // Adds the parts to a model whose cells are prepared
  addTo(model) {
    const {media} = this;
    if (!this.hasNewRels) return;
    const {ids, structures, values} = this._lists();
    const parts = [
      {
        type: lazy.RelType.RichValueRel,
        name: 'richData/richValueRel.xml',
        contentType: contentType('richvaluerel'),
        data: `${HEAD}<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${RELATIONSHIPS}">${ids
          .map((_, i) => `<rel r:id="rId${i + 1}"/>`)
          .join('')}</richValueRels>`,
        rels: ids.map((id, i) => ({
          Id: `rId${i + 1}`,
          Type: lazy.RelType.Image,
          Target: `../media/${media[id].name}.${media[id].extension}`,
        })),
      },
      {
        type: lazy.RelType.RichValue,
        name: 'richData/rdrichvalue.xml',
        contentType: contentType('rdrichvalue'),
        data: `${HEAD}<rvData xmlns="${RICH_DATA}" count="${values.length}">${values.join('')}</rvData>`,
      },
      {
        type: lazy.RelType.RichValueStructure,
        name: 'richData/rdrichvaluestructure.xml',
        contentType: contentType('rdrichvaluestructure'),
        data: `${HEAD}<rvStructures xmlns="${RICH_DATA}" count="${structures.length}">${structures.join(
          ''
        )}</rvStructures>`,
      },
      {
        type: lazy.RelType.RichValueTypes,
        name: 'richData/rdRichValueTypes.xml',
        contentType: contentType('rdrichvaluetypes'),
        data: TYPES_INFO,
      },
    ].filter(({type}) => this.isOwn || type === lazy.RelType.RichValueRel);
    model.preservedParts = (model.preservedParts || []).concat(
      parts.map(({name, contentType: type, data, rels = []}) => ({name: `xl/${name}`, contentType: type, data, rels}))
    );
    model.preservedRels = (model.preservedRels || []).concat(parts.map(({type, name}) => ({Type: type, Target: name})));
  }
}

module.exports = {CellPictures, readCellPictures, setCellPictures};
