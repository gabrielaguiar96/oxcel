/* eslint-disable no-await-in-loop */
// What a sheet of a file has and its model does not: the elements around the rows, the parts that hang
// from it, the controls, and what notes and tables have. See preserve-read.js
const RelType = require('../rel-type');
const lazy = require('../../utils/lazy')({
  rules: () => require('./rules'),
  Xml: () => require('./xml'),
  Capture: () => require('./capture'),
  Notes: () => require('./notes'),
});

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
// these are in the models, or have a place of their own here
const OWN_TYPES = new Set([RelType.Comments, RelType.Table, RelType.ThreadedComment]);
// of no use without an element that has their id
const NEED_ELEMENT = new Set([
  RelType.Image,
  RelType.VmlDrawing,
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
]);

// the id of the rel of an element
const relIdOf = ({attributes}, spaces) => {
  for (const [name, value] of attributes) {
    if (/:id$/.test(name) && (!spaces || spaces.get(name.slice(0, -3)) === lazy.Capture.REL)) return value;
  }
  return undefined;
};

const isNoLink = ({Type}) => Type !== RelType.Hyperlink;

const isEmpty = object => !Object.keys(object).length;

// `x:slicer name="..."` of the parts of slicers and timelines
const namesIn = data => {
  const text = data.toString();
  const root = lazy.Xml.rootOf(text);
  if (!root) return [];
  return lazy.Xml.innerOf(text, root)
    .map(node => node.get('name'))
    .filter(Boolean);
};

const readConversation = async (pack, worksheet, {part, rels, own}) => {
  const commentsRel = rels.find(({Type}) => Type === RelType.Comments);
  const name = commentsRel && pack.find(pack.resolve(part, commentsRel.Target));
  const {comments = []} = (name && pack.model.comments[commentsRel.Target]) || {};
  const extras = comments.length ? lazy.Notes.readTexts(await pack.text(name)) : {};

  const shapesId = own.ids.get('legacyDrawing');
  const vmlRel = shapesId && rels.find(({Id, Type}) => Id === shapesId && Type === RelType.VmlDrawing);
  const vmlName = vmlRel && pack.find(pack.resolve(part, vmlRel.Target));
  const drawing = vmlName && lazy.Notes.readShapes(await pack.vmlText(vmlName));
  const result = {};
  if (drawing) {
    const vmlRels = (await pack.relsOf(vmlName)) || [];
    const found = new Map();
    const hasAll = async xml => {
      for (const id of lazy.Notes.relIdsOf(xml)) {
        if (!found.has(id)) {
          const rel = vmlRels.find(({Id}) => Id === id);
          if (!rel) pack.damage.add(vmlName.replace(/[^/]*$/, '_rels/$&.rels'), vmlRels.length ? `has no ${id}` : 'is missing');
          found.set(id, rel ? await pack.follow(vmlName, rel, 'drawing') : null);
        }
        if (!found.get(id)) return false;
      }
      return true;
    };
    const shapes = [];
    for (const shape of drawing.shapes) {
      if (await hasAll(shape.xml)) shapes.push(shape);
      else pack.warnings.add('controls', pack.sheetName);
    }
    for (const [address, xml] of drawing.notes) {
      if (xml && extras[address] && !lazy.Notes.PLAIN.test(xml) && (await hasAll(xml))) extras[address].shape = xml;
    }
    const used = shapes.map(({xml}) => xml).concat(Object.values(extras).map(({shape}) => shape || ''));
    const types = drawing.types.filter(({id}) => id && used.some(xml => xml.includes(`"#${id}"`)));
    const kept = [...found.values()].filter(Boolean);
    if (shapes.length || (types.length && used.some(Boolean))) {
      result.vml = {types, shapes};
      if (kept.length) result.vml.rels = kept;
    }
  }

  const models = new Map(comments.map(comment => [comment.ref, comment]));
  // what the model of a note gets from its shape
  const {comments: looks = []} = (vmlName && pack.model.vmlDrawings[vmlRel.Target]) || {};
  let byCell;
  const lookAt = ref => {
    if (!byCell) byCell = new Map(looks.filter(({isNote}) => isNote).map(({cell, isNote, ...look}) => [cell, look]));
    return byCell.get(ref);
  };
  const notes = {};
  Object.keys(extras).forEach(ref => {
    const {author, uid, guid, more, shape} = extras[ref];
    const comment = models.get(ref);
    if (!comment) return;
    const isPlain = (author === undefined || author === 'Author') && !uid && !guid && !more && !shape;
    if (isPlain) return;
    notes[ref] = {text: lazy.Notes.textOf(comment.note)};
    if (author !== undefined) notes[ref].author = author;
    if (uid) notes[ref].uid = uid;
    if (guid) notes[ref].guid = guid;
    if (more) notes[ref].more = more;
    if (shape) Object.assign(notes[ref], {shape, look: lazy.Notes.lookOf({...comment.note, ...lookAt(ref)})});
  });
  if (!isEmpty(notes)) result.notes = notes;

  const threads = [];
  for (const rel of rels.filter(({Type}) => Type === RelType.ThreadedComment)) {
    const found = await pack.follow(part, rel, 'other');
    if (found && found.part) threads.push(found);
    else pack.warnings.add('parts', pack.sheetName);
  }
  if (threads.length) result.threads = threads;
  return result;
};

const readSheet = async (pack, worksheet, {part, rels: all, readRels, ignored, text}) => {
  const top = lazy.Capture.topOf(text);
  // ExcelJS reads no sheet with other names
  if (!top || top.uri !== MAIN || top.root.name.includes(':')) return {};
  // most sheets of a workbook with many
  if (!all.length && lazy.Capture.isAllKnown(text, lazy.rules.worksheet)) return {own: {}, slicers: []};
  // a sheet may have many links, and nothing here is about them
  const rels = all.filter(isNoLink);
  const ids = new Map();
  top.find(['drawing', 'legacyDrawing', 'picture']).forEach(node => ids.set(node.local, relIdOf(node)));
  const ownIds = new Set(ids.values());
  let kept = await readRels(
    pack,
    part,
    rels,
    ({Id, Type}) => OWN_TYPES.has(Type) || (ownIds.has(Id) && NEED_ELEMENT.has(Type))
  );
  const relOf = new Map(kept.map(rel => [rel.Id, rel]));
  // ExcelJS looks at the picture of the background only by its id
  const elements = lazy.Capture.capture(text, lazy.rules.worksheet, {
    main: MAIN,
    ignored,
    isKept: list => list.every(id => relOf.has(id)),
    lost: name =>
      pack.warnings.add(name === 'controls' || name === 'oleObjects' ? 'controls' : 'elements', pack.sheetName),
  });
  const own = await readConversation(pack, worksheet, {part, rels, own: {ids}});
  if (elements.length) own.elements = elements;
  const phonetics = elements.find(xml => xml.startsWith('<phoneticPr'));
  const fontId = phonetics && lazy.Xml.rootOf(phonetics).attributes.get('fontId');
  const {fonts = []} = (pack.model.styles && pack.model.styles.model) || {};
  // the list of the fonts is a new one in each file
  if (fonts[fontId]) own.phoneticFont = fonts[fontId];
  const joined = elements.join('');
  kept = kept.filter(({Id, Type}) => !NEED_ELEMENT.has(Type) || joined.includes(`"${Id}"`));
  if (kept.length) own.rels = kept;

  // the slicers that a drawing may show
  const slicers = kept
    .filter(({Type, part: found}) => found && (Type === RelType.Slicer || Type === RelType.Timeline))
    .flatMap(({part: found}) => namesIn(found.data));
  // ExcelJS would take the picture of a header for the picture of a note
  if (kept.length) {
    const keptIds = new Set(kept.map(({Id}) => Id));
    pack.model.worksheetRels[worksheet.sheetNo] = all.filter(({Id}) => !keptIds.has(Id));
  }
  return {own, slicers};
};

// True if there is nothing to keep of a table. `index` is of ../../utils/fast-sax.js. The ids of the columns are not in
// the models, but almost always they are 1, 2, 3...
const isPlainTable = index => {
  const {nodes, next} = index;
  if (nodes[0].attributes.xmlns !== MAIN || !lazy.Capture.isKnown(index, 0, lazy.rules.usualTable)) return false;
  for (let k = 1; k < next[0]; k = next[k]) {
    if (nodes[k].name === 'tableColumns') {
      let id = 0;
      for (let child = k + 1; child < next[k]; child = next[child]) {
        if (+nodes[child].attributes.id !== ++id) return false;
      }
    }
  }
  return true;
};

// The rest of the tables. Their columns are objects that the user can move, so each has its own rest
const readTables = async pack => {
  const {model} = pack;
  // slicers find a table by its number, and pivot tables by its name
  const isWanted = [...pack.parts.values()].some(
    part =>
      part &&
      ((/slicerCache\+xml$/i.test(part.contentType) && part.data.includes('tableSlicerCache')) ||
        (/pivotCacheDefinition\+xml$/i.test(part.contentType) && part.data.includes('worksheetSource')))
  );
  let isUsed = false;
  for (const key of Object.keys(model.tables)) {
    const name = pack.find(pack.resolve('xl/worksheets/sheet1.xml', key));
    const table = model.tables[key];
    if (pack.plain.has(name) && !isWanted && !pack.hasRels(name)) continue;
    const text = name && table ? await pack.text(name) : '';
    const top = lazy.Capture.topOf(text);
    if (top && top.uri === MAIN && !top.root.name.includes(':')) {
      const rels = [];
      for (const rel of (await pack.relsOf(name)) || []) {
        const found = await pack.follow(name, rel, 'other');
        if (found) rels.push(found);
        else pack.warnings.add('parts');
      }
      const list = top.find(['tableColumns'])[0];
      const ids = list ? lazy.Xml.innerOf(text, list).map(node => node.get('id')) : [];
      const isPlain = ids.every((id, i) => +id === i + 1);
      const elements = lazy.Capture.capture(text, lazy.rules.table, {
        main: MAIN,
        isKept: wanted => wanted.every(id => rels.some(({Id}) => Id === id)),
      });
      const at = elements.findIndex(xml => xml.startsWith('<tableColumns'));
      const isMore = elements.length > (at < 0 ? 0 : 1) || rels.length || isWanted;
      const columns = [];
      if (at >= 0) {
        const [xml] = elements.splice(at, 1);
        const parent = lazy.Xml.rootOf(xml);
        const scope = lazy.Xml.scopeOf(parent.attributes);
        lazy.Xml.innerOf(xml, parent).forEach(node => {
          const own = lazy.Xml.alone(xml.slice(node.start, node.end), node, scope, MAIN);
          columns.push(lazy.Xml.tagOf(node.name, own, node.isEmpty ? '' : xml.slice(node.open, node.close)));
        });
      }
      const hasColumns = columns.some(xml => lazy.Xml.rootOf(xml).attributes.size > 1 || !lazy.Xml.rootOf(xml).isEmpty);
      if (isMore || hasColumns || !isPlain) {
        isUsed = true;
        table.preserved = {id: +top.root.get('id') || undefined, name: table.displayName || table.name};
        if (elements.length) table.preserved.elements = elements;
        if (rels.length) table.preserved.rels = rels;
        // each has its id at least, so that there is one for each column
        if (columns.length === (table.columns || []).length) {
          table.columns.forEach((column, i) => (column.preserved = columns[i]));
        }
      }
    }
  }
  return isUsed;
};

module.exports = {readSheet, readTables, isPlainTable, relIdOf, namesIn};
