// The notes of a sheet have two parts: the texts, and a drawing in VML, an old language of Internet
// Explorer. The same drawing has the controls of the sheet. oxcel models the text of a note, its
// margins and its protection. This keeps the rest: the author, the size and the look of a note, the
// controls, and which notes are the first message of a conversation.
//
// For a sheet it is
//  vml: {types: [{id, xml}], shapes: [{id, xml}], rels}, what is not a note
//  notes: {A1: {author, uid, more, shape, text, look}}, with `text` and `look` to know if it changed
const lazy = require('../../utils/lazy')({
  utils: () => require('../../utils/utils'),
  _: () => require('../../utils/under-dash'),
  Note: () => require('../../doc/note'),
  colCache: () => require('../../utils/col-cache'),
  Hash: () => require('./hash'),
  Xml: () => require('./xml'),
});

const VML = {
  v: 'urn:schemas-microsoft-com:vml',
  o: 'urn:schemas-microsoft-com:office:office',
  x: 'urn:schemas-microsoft-com:office:excel',
};
const REL_IDS = /\s(?:o:relid|r:id|r:pict|r:href|o:relpict)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
// the shape that oxcel gives to a new note. All that it says is in the model
const PLAIN = new RegExp(
  [
    'margin-left:105\\.3pt;margin-top:10\\.5pt;width:[\\d.]{1,20}pt;height:[\\d.]{1,20}pt;z-index:1',
    'visibility:(?:hidden|visible)" fillcolor="infoBackground \\[80\\]"',
  ].join(';')
);
const FIRST_ID = 1025;
// how many ids a drawing gets at once
const BLOCK = 1024;

// Internet Explorer did not need the end of these tags, that Excel writes in the text of a button. An
// XML parser does
const closeTags = text =>
  /<(?:br|hr)[\s>]/i.test(text)
    ? text
        .replace(/<(br|hr)(\s[^<>]*)?>/gi, (tag, name, rest = '') => (rest.endsWith('/') ? tag : `<${name}${rest}/>`))
        .replace(/<\/(?:br|hr)\s*>/gi, '')
    : text;

const relIdsOf = xml => {
  const ids = [];
  REL_IDS.lastIndex = 0;
  for (let match = REL_IDS.exec(xml); match; match = REL_IDS.exec(xml)) ids.push(match[1] || match[2]);
  return ids.filter(Boolean);
};

const contentOf = (text, node) => (node.isEmpty ? '' : text.slice(node.open, node.close));

// The same as readShapes does for a note with the shape that oxcel gives it, from the places that the parser has seen:
// its address, or undefined for all other shapes. `k` is its number in `index`
const plainNoteAt = (text, index, k) => {
  const {names, next, starts, opens, closes} = index;
  if (names[k] !== 'v:shape' || !PLAIN.test(text.slice(starts[k], opens[k]))) return undefined;
  for (let child = k + 1; child < next[k]; child = next[child]) {
    if (names[child] === 'x:ClientData') {
      if (text.slice(starts[child], opens[child]) !== '<x:ClientData ObjectType="Note">') return undefined;
      let row;
      let col;
      for (let item = child + 1; item < next[child]; item = next[item]) {
        if (names[item] === 'x:Row') row = parseInt(text.slice(opens[item], closes[item]), 10);
        else if (names[item] === 'x:Column') col = parseInt(text.slice(opens[item], closes[item]), 10);
      }
      return row >= 0 && col >= 0 ? lazy.colCache.encodeAddress(row + 1, col + 1) : undefined;
    }
  }
  return undefined;
};

// {row, col} of a note, counted from 0, or undefined for all other shapes
const placeOf = (text, shape) => {
  const data = lazy.Xml.innerOf(text, shape).find(({local}) => local === 'ClientData');
  if (!data || data.get('ObjectType') !== 'Note') return undefined;
  const place = {};
  lazy.Xml.innerOf(text, data).forEach(node => {
    if (node.local === 'Row') place.row = parseInt(contentOf(text, node), 10);
    if (node.local === 'Column') place.col = parseInt(contentOf(text, node), 10);
  });
  return place.row >= 0 && place.col >= 0 ? place : {};
};

// The shapes of a drawing: {types, shapes, notes: Map of A1 => xml, or undefined for a note with the shape
// that oxcel gives it}
const readShapes = text => {
  const root = lazy.Xml.rootOf(text);
  if (!root || root.local !== 'xml') return undefined;
  const scope = lazy.Xml.scopeOf(root.attributes);
  Object.keys(VML).forEach(prefix => scope.spaces.get(prefix) === VML[prefix] && scope.spaces.delete(prefix));
  const types = [];
  const shapes = [];
  const notes = new Map();
  const read = node => {
    if (node.local === 'shapelayout') return;
    const xml = text.slice(node.start, node.end);
    const id = node.get('id');
    const isType = node.local === 'shapetype';
    const place = isType ? undefined : placeOf(text, node);
    // most notes have the shape that oxcel gives them, and nothing to keep
    const isPlain = !!place && PLAIN.test(xml);
    const own = isPlain
      ? undefined
      : lazy.Xml.tagOf(node.name, lazy.Xml.alone(xml, node, scope), contentOf(text, node));
    if (isType) {
      types.push({id, xml: own});
      return;
    }
    const address =
      place && place.row !== undefined
        ? lazy.colCache.encodeAddress(place.row + 1, place.col + 1)
        : undefined;
    if (!place) shapes.push({id, xml: own});
    else if (address && !notes.has(address)) notes.set(address, own);
  };
  const index = lazy.Xml.indexes.get(text);
  if (index) {
    for (let k = 1; k < index.next[0]; k = index.next[k]) {
      const address = plainNoteAt(text, index, k);
      if (!address) read(lazy.Xml.nodeAt(text, index, k));
      else if (!notes.has(address)) notes.set(address, undefined);
    }
  } else {
    lazy.Xml.innerOf(text, root).forEach(read);
  }
  return {types, shapes, notes};
};

const textOf = ({texts = []} = {}) => texts.map(({text}) => text).join('');
const lookOf = note => {
  const {margins, protection, editAs, visible, size} = lazy._.deepMerge({}, lazy.Note.DEFAULT_CONFIGS.note, note || {});
  // LibreOffice says nothing of the margins
  const whole = margins && margins.inset ? margins : {...margins, inset: lazy.Note.DEFAULT_CONFIGS.note.margins.inset};
  return JSON.stringify([whole, protection, editAs, !!visible, size]);
};

// what a file has of each note: {A1: {author, uid, more}}
const readTexts = text => {
  const notes = {};
  const root = lazy.Xml.rootOf(text);
  if (!root) return notes;
  const scope = lazy.Xml.scopeOf(root.attributes);
  const top = lazy.Xml.innerOf(text, root);
  const authors = [];
  top
    .filter(({local}) => local === 'authors')
    .forEach(node =>
      lazy.Xml.innerOf(text, node).forEach(author =>
        authors.push(lazy.utils.xmlDecode(contentOf(text, author)))
      )
    );
  top
    .filter(({local}) => local === 'commentList')
    .forEach(node =>
      lazy.Xml.innerOf(text, node).forEach(comment => {
        const note = {author: authors[comment.get('authorId')]};
        comment.names.forEach(name => {
          if (lazy.Xml.localOf(name) === 'uid') note.uid = comment.get(name);
          if (name === 'guid') note.guid = comment.get(name);
        });
        const others = lazy.Xml.innerOf(text, comment).filter(({local}) => local !== 'text');
        const inner = others.length ? lazy.Xml.scopeOf(comment.attributes, scope) : undefined;
        note.more = others
          .map(child =>
            lazy.Xml.tagOf(
              child.name,
              lazy.Xml.alone(text.slice(child.start, child.end), child, inner, scope.spaces.get('')),
              contentOf(text, child)
            )
          )
          .join('');
        const ref = comment.get('ref');
        if (ref) notes[ref.replace(/\$/g, '')] = note;
      })
    );
  return notes;
};

// ---------------------------------------------------------------------------------------------
// writing

const withAttribute = (xml, name, value) => {
  const node = lazy.Xml.rootOf(xml);
  const attributes = new Map(node.attributes);
  attributes.set(name, value);
  return lazy.Xml.tagOf(node.name, attributes, contentOf(xml, node));
};

// the shape of a note that is in another cell now
const moveShape = (xml, from, to) => {
  const shape = lazy.Xml.rootOf(xml);
  const [by, down] = [to.col - from.col, to.row - from.row];
  const data = lazy.Xml.innerOf(xml, shape).find(({local}) => local === 'ClientData');
  if (!data) return xml;
  const content = lazy.Xml.innerOf(xml, data)
    .map(node => {
      const own = contentOf(xml, node);
      const make = text => lazy.Xml.tagOf(node.name, node.attributes, text);
      if (node.local === 'Row') return make(String(to.row - 1));
      if (node.local === 'Column') return make(String(to.col - 1));
      if (node.local === 'Anchor') {
        // column, offset, row, offset, and the same for the other corner
        const numbers = own.split(',').map(Number);
        if (numbers.length !== 8 || numbers.some(Number.isNaN)) return xml.slice(node.start, node.end);
        [0, 4].forEach(i => (numbers[i] = Math.max(0, numbers[i] + by)));
        [2, 6].forEach(i => (numbers[i] = Math.max(0, numbers[i] + down)));
        return make(numbers.join(', '));
      }
      return xml.slice(node.start, node.end);
    })
    .join('');
  return xml.slice(0, data.open) + content + xml.slice(data.close);
};

// a GUID that depends on another one
const otherId = (id, more) =>
  id.replace(
    /^(\{?)[0-9a-f]{8}/i,
    (_all, start) => start + (lazy.Hash.hash(id + more) % 0x100000000).toString(16).toUpperCase().padStart(8, '0')
  );

// The threads whose first message is still a note of the sheet. `places` is a Map of the id of a message
// => {ref, uid}, and `uid` is another one in a copy of the sheet
const followThreads = (data, places) => {
  const text = data.toString();
  const root = lazy.Xml.rootOf(text);
  if (!root) return undefined;
  let count = 0;
  const ids = new Map();
  const newId = (id, first) => {
    if (first === places.get(first).uid) return id;
    if (!ids.has(id)) ids.set(id, id === first ? places.get(first).uid : otherId(id, first + places.get(first).uid));
    return ids.get(id);
  };
  const content = lazy.Xml.innerOf(text, root)
    .map(node => {
      const {attributes} = node;
      const id = attributes.get('id');
      const parent = attributes.get('parentId');
      const first = parent || id;
      if (node.local !== 'threadedComment') return text.slice(node.start, node.end);
      if (!places.has(first)) return '';
      count++;
      const own = new Map(attributes);
      own.set('ref', places.get(first).ref);
      own.set('id', newId(id, first));
      if (parent) own.set('parentId', places.get(first).uid);
      return lazy.Xml.tagOf(node.name, own, contentOf(text, node));
    })
    .join('');
  return count
    ? Buffer.from(text.slice(0, root.start) + lazy.Xml.tagOf(root.name, root.attributes, content))
    : undefined;
};

const numberOf = id => {
  const [, number] = /^_x0000_[sit](\d{1,9})$/.exec(id || '') || [];
  return number === undefined ? undefined : +number;
};

// `text` is the drawing that VmlNotesXform makes for the notes, in the same order as `comments`
const writeShapes = (text, comments, {types = [], shapes = [], rels = []} = {}) => {
  const root = lazy.Xml.rootOf(text);
  const nodes = lazy.Xml.innerOf(text, root);
  const relIds = new Set(rels.map(({Id}) => Id));
  const taken = new Set(shapes.map(({id}) => id));
  const kept = comments.map(({shape}) => (shape && relIdsOf(shape).every(id => relIds.has(id)) ? shape : undefined));
  const ids = kept.map(shape => {
    const id = shape && lazy.Xml.rootOf(shape).attributes.get('id');
    if (!id || taken.has(id)) return undefined;
    taken.add(id);
    return id;
  });
  let next = FIRST_ID;
  const nextId = () => {
    while (taken.has(`_x0000_s${next}`)) next++;
    taken.add(`_x0000_s${next}`);
    return `_x0000_s${next}`;
  };
  const known = new Set();
  const all = [];
  const addType = ({id, xml}) => {
    if (id && known.has(id)) return;
    known.add(id);
    all.push(xml);
  };
  types.forEach(addType);
  nodes
    .filter(({local}) => local === 'shapetype')
    .forEach(node => addType({id: node.attributes.get('id'), xml: text.slice(node.start, node.end)}));
  const notes = nodes
    .filter(({local}) => local === 'shape')
    .map((node, i) => {
      let xml = kept[i] || text.slice(node.start, node.end);
      const {color} = comments[i];
      if (!kept[i] && color) xml = withAttribute(xml, 'fillcolor', color);
      return ids[i] ? xml : withAttribute(xml, 'id', nextId());
    });
  const numbers = [...taken].map(numberOf).filter(number => number !== undefined);
  const blocks = [...new Set(numbers.map(number => Math.floor(number / BLOCK)))].sort((a, b) => a - b);
  const layout = `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${blocks.join(',') || 1}"/></o:shapelayout>`;
  const content = layout + all.join('') + notes.join('') + shapes.map(({xml}) => xml).join('');
  return text.slice(0, root.start) + lazy.Xml.tagOf(root.name, root.attributes, content);
};

module.exports = {
  PLAIN,
  closeTags,
  relIdsOf,
  readShapes,
  readTexts,
  textOf,
  lookOf,
  moveShape,
  writeShapes,
  followThreads,
  otherId,
};
