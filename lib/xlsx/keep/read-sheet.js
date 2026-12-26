/* eslint-disable no-await-in-loop */
// What a sheet of a file has and its model does not: the elements around the rows, the parts that hang
// from it, the controls, and what notes and tables have. See preserve-read.js
const RelType = require('../rel-type');
const rules = require('./rules');
const {rootOf, innerOf, tagOf, scopeOf, alone} = require('./xml');
const {capture, topOf, REL} = require('./capture');
const {readShapes, readTexts, relIdsOf, textOf, lookOf, PLAIN, closeTags} = require('./notes');

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
// these are in the models, or have a place of their own here
const OWN_TYPES = new Set([RelType.Comments, RelType.Table, RelType.Hyperlink, RelType.ThreadedComment]);
// of no use without an element that has their id
const NEED_ELEMENT = new Set([
  RelType.Image,
  RelType.VmlDrawing,
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
]);

// the id of the rel of an element
const relIdOf = ({attributes}, spaces) => {
  for (const [name, value] of attributes) {
    if (/:id$/.test(name) && (!spaces || spaces.get(name.slice(0, -3)) === REL)) return value;
  }
  return undefined;
};

const isEmpty = object => !Object.keys(object).length;

// `x:slicer name="..."` of the parts of slicers and timelines
const namesIn = data => {
  const text = data.toString();
  const root = rootOf(text);
  if (!root) return [];
  return innerOf(text, root)
    .map(({attributes}) => attributes.get('name'))
    .filter(Boolean);
};

const readConversation = async (pack, worksheet, {part, rels, own}) => {
  const commentsRel = rels.find(({Type}) => Type === RelType.Comments);
  const name = commentsRel && pack.find(pack.resolve(part, commentsRel.Target));
  const {comments = []} = (name && pack.model.comments[name.replace(/^xl\//, '../')]) || {};
  const extras = comments.length ? readTexts(await pack.text(name)) : {};

  const shapesId = own.ids.get('legacyDrawing');
  const vmlRel = shapesId && rels.find(({Id, Type}) => Id === shapesId && Type === RelType.VmlDrawing);
  const vmlName = vmlRel && pack.find(pack.resolve(part, vmlRel.Target));
  const drawing = vmlName && readShapes(closeTags(await pack.text(vmlName)));
  const result = {};
  if (drawing) {
    // ExcelJS takes the first shape for the first note, but controls are shapes too
    const model = pack.model.vmlDrawings[vmlName.replace(/^xl\//, '../')];
    if (model && model.comments.length === drawing.order.length) {
      const byAddress = new Map(drawing.order.map((address, i) => [address, model.comments[i]]));
      const isKnown = comments.every(({ref}) => byAddress.has(ref));
      if (isKnown) model.comments = comments.map(({ref}) => byAddress.get(ref));
    }
    const vmlRels = (await pack.relsOf(vmlName)) || [];
    const found = new Map();
    const hasAll = async xml => {
      for (const id of relIdsOf(xml)) {
        if (!found.has(id)) {
          const rel = vmlRels.find(({Id}) => Id === id);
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
      if (extras[address] && !xml.includes(PLAIN) && (await hasAll(xml))) extras[address].shape = xml;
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
  const byRef = pack.model.vmlDrawings[(vmlName || '').replace(/^xl\//, '../')];
  const notes = {};
  Object.keys(extras).forEach(ref => {
    const {author, uid, guid, more, shape} = extras[ref];
    const comment = models.get(ref);
    if (!comment) return;
    const isPlain = (author === undefined || author === 'Author') && !uid && !guid && !more && !shape;
    if (isPlain) return;
    const look = byRef && byRef.comments[comments.indexOf(comment)];
    notes[ref] = {text: textOf(comment.note)};
    if (author !== undefined) notes[ref].author = author;
    if (uid) notes[ref].uid = uid;
    if (guid) notes[ref].guid = guid;
    if (more) notes[ref].more = more;
    if (shape) Object.assign(notes[ref], {shape, look: lookOf({...comment.note, ...look})});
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

const readSheet = async (pack, worksheet, {part, rels, readRels, ignored, text}) => {
  const top = topOf(text);
  // ExcelJS reads no sheet with other names
  if (!top || top.uri !== MAIN || top.root.name.includes(':')) return {};
  const ids = new Map();
  top.nodes.forEach(node => {
    if (['drawing', 'legacyDrawing', 'picture'].includes(node.local)) ids.set(node.local, relIdOf(node));
  });
  const ownIds = new Set(ids.values());
  let kept = await readRels(
    pack,
    part,
    rels,
    ({Id, Type}) => OWN_TYPES.has(Type) || (ownIds.has(Id) && NEED_ELEMENT.has(Type))
  );
  const relOf = new Map(kept.map(rel => [rel.Id, rel]));
  // ExcelJS looks at the picture of the background only by its id
  const elements = capture(text, rules.worksheet, {
    main: MAIN,
    ignored,
    isKept: list => list.every(id => relOf.has(id)),
    lost: name =>
      pack.warnings.add(name === 'controls' || name === 'oleObjects' ? 'controls' : 'elements', pack.sheetName),
  });
  const own = await readConversation(pack, worksheet, {part, rels, own: {ids}});
  if (elements.length) own.elements = elements;
  const phonetics = elements.find(xml => xml.startsWith('<phoneticPr'));
  const fontId = phonetics && rootOf(phonetics).attributes.get('fontId');
  const {fonts = []} = (pack.model.styles && pack.model.styles.model) || {};
  // the list of the fonts is a new one in each file
  if (fonts[fontId]) own.phoneticFont = fonts[fontId];
  const all = elements.join('');
  kept = kept.filter(({Id, Type}) => !NEED_ELEMENT.has(Type) || all.includes(`"${Id}"`));
  if (kept.length) own.rels = kept;

  // the slicers that a drawing may show
  const slicers = kept
    .filter(({Type, part: found}) => found && (Type === RelType.Slicer || Type === RelType.Timeline))
    .flatMap(({part: found}) => namesIn(found.data));
  // ExcelJS would take the picture of a header for the picture of a note
  const keptIds = new Set(kept.map(({Id}) => Id));
  pack.model.worksheetRels[worksheet.sheetNo] = rels.filter(({Id}) => !keptIds.has(Id));
  return {own, slicers};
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
    const name = pack.find(key.replace(/^\.\.\//, 'xl/'));
    const table = model.tables[key];
    const text = name && table ? await pack.text(name) : '';
    const top = topOf(text);
    if (top && top.uri === MAIN && !top.root.name.includes(':')) {
      const rels = [];
      for (const rel of (await pack.relsOf(name)) || []) {
        const found = await pack.follow(name, rel, 'other');
        if (found) rels.push(found);
        else pack.warnings.add('parts');
      }
      const elements = capture(text, rules.table, {
        main: MAIN,
        isKept: ids => ids.every(id => rels.some(({Id}) => Id === id)),
      });
      const at = elements.findIndex(xml => xml.startsWith('<tableColumns'));
      const list = top.nodes.find(({local}) => local === 'tableColumns');
      const ids = list ? innerOf(text, list).map(({attributes}) => attributes.get('id')) : [];
      const isPlain = ids.every((id, i) => +id === i + 1);
      const isMore = elements.length > (at < 0 ? 0 : 1) || rels.length || isWanted;
      const columns = [];
      if (at >= 0) {
        const [xml] = elements.splice(at, 1);
        const parent = rootOf(xml);
        const scope = scopeOf(parent.attributes);
        innerOf(xml, parent).forEach(node => {
          const own = alone(xml.slice(node.start, node.end), node, scope, MAIN);
          columns.push(tagOf(node.name, own, node.isEmpty ? '' : xml.slice(node.open, node.close)));
        });
      }
      const hasColumns = columns.some(xml => rootOf(xml).attributes.size > 1 || !rootOf(xml).isEmpty);
      if (isMore || hasColumns || !isPlain) {
        isUsed = true;
        table.preserved = {id: +top.root.attributes.get('id') || undefined, name: table.displayName || table.name};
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

module.exports = {readSheet, readTables, relIdOf, namesIn};
