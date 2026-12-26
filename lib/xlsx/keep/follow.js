// Changes in the XML that is kept, for the sheets and the cells that it talks about have changed
const utils = require('../../utils/utils');
const colCache = require('../../utils/col-cache');
const {innerOf, rootOf, tagOf} = require('./xml');
const {moveReference, moveRanges, spanAfter, moveEdge} = require('./moves');

// Goes through the elements of a text. `visit(node, attributes, text)` changes `attributes`, and gives
// the new text of an element that has no others inside, or undefined. It gives DROP for one that must
// go, and DROP_PARENT if the one around it means nothing without it
const MAX_COLUMN = 16384;
const DROP = Symbol('drop');
const DROP_PARENT = Symbol('drop parent');

// nothing that oxcel knows is deeper, and each level takes its time
const MAX_DEPTH = 30;

const walk = (xml, node, visit, depth = 0) => {
  const attributes = new Map(node.attributes);
  const inner = depth < MAX_DEPTH ? innerOf(xml, node) : [];
  const content = node.isEmpty ? '' : xml.slice(node.open, node.close);
  const result = visit(node, attributes, inner.length ? undefined : content);
  if (result === DROP || result === DROP_PARENT) return result;
  if (!inner.length) return tagOf(node.name, attributes, result === undefined ? content : result);
  let all = '';
  for (const child of inner) {
    const own = walk(xml, child, visit, depth + 1);
    if (own === DROP_PARENT) return DROP;
    if (own !== DROP) all += own;
  }
  // a list without its items
  return all ? tagOf(node.name, attributes, all) : DROP;
};

// a whole element, or undefined
const change = (xml, visit) => {
  const root = rootOf(xml);
  if (!root) return xml;
  const result = walk(xml, root, visit);
  return typeof result === 'string' ? result : undefined;
};

// Takes away the elements that point to rels that are gone
const withoutRels = (xml, ids) => {
  if (!ids.size || ![...ids].some(id => xml.includes(`"${id}"`))) return xml;
  return change(xml, ({attributes}) => {
    for (const [name, value] of attributes) {
      if (/:(?:id|embed|link|pict)$/.test(name) && ids.has(value)) return DROP;
    }
    return undefined;
  });
};

// attributes with a list of ranges, and those with one cell or range
const LISTS = ['sqref'];
const RANGES = ['ref', 'activeCell', 'topLeftCell', 'sourceRef'];
// `r` is the address only in these
const CELLS = new Set(['cellWatch', 'inputCells', 'cellSmartTags', 'cell']);
const FORMULAS = new Set(['f', 'formula', 'formula1', 'formula2']);

// `id` is the row or the column before the break
const moveBreaks = (xml, moves, axis) => {
  let count = 0;
  const seen = new Set();
  const result = change(xml, ({local}, attributes) => {
    if (local !== 'brk') return undefined;
    const id = +attributes.get('id');
    const place = spanAfter([id, id], moves, axis);
    if (!place || seen.has(place[0])) return DROP;
    seen.add(place[0]);
    attributes.set('id', String(place[0]));
    count++;
    return undefined;
  });
  return result && result.replace(/ (count|manualBreakCount)="\d+"/g, (_all, name) => ` ${name}="${count}"`);
};

// The criteria of a filter say which column of the filter they are for, counted from 0
const moveCriteria = (xml, moves) => {
  const [first] = /[A-Z]+/i.exec(rootOf(xml).attributes.get('ref') || '') || [];
  if (!first) return xml;
  const left = colCache.l2n(first.toUpperCase());
  const now = spanAfter([left, MAX_COLUMN], moves, 'column');
  if (!now) return undefined;
  return change(xml, ({local}, attributes) => {
    if (local !== 'filterColumn') return undefined;
    const column = left + (+attributes.get('colId') || 0);
    const place = spanAfter([column, column], moves, 'column');
    if (!place) return DROP;
    attributes.set('colId', String(place[0] - now[0]));
    return undefined;
  });
};

const followParts = (xml, own, references) => {
  const {moves} = own;
  let anchor;
  return change(xml, ({local}, attributes, text) => {
    if (moves.length) {
      const isOther = local === 'dataRef' && attributes.has('sheet');
      for (const name of LISTS) {
        if (attributes.has(name)) {
          const ranges = moveRanges(attributes.get(name), moves);
          if (!ranges) return DROP;
          attributes.set(name, ranges);
        }
      }
      for (const name of isOther ? [] : RANGES) {
        if (attributes.has(name)) {
          const range = moveReference(attributes.get(name), moves);
          if (!range) {
            // the view stays without the place that it had
            if (name === 'activeCell' || name === 'topLeftCell') attributes.delete(name);
            else return DROP;
          } else {
            attributes.set(name, range);
          }
        }
      }
      if (CELLS.has(local) && attributes.has('r')) {
        const cell = moveReference(attributes.get('r'), moves);
        if (!cell) return DROP;
        attributes.set('r', cell);
      }
      if (local === 'sqref' && text) return moveRanges(text, moves) || DROP_PARENT;
      if (local === 'col' && attributes.has('min')) {
        const span = spanAfter([+attributes.get('min'), +attributes.get('max')], moves, 'column');
        if (!span) return DROP;
        attributes.set('min', String(span[0]));
        attributes.set('max', String(span[1]));
      }
      if (local === 'anchor') anchor = true;
      if (anchor && (local === 'row' || local === 'col') && /^\d+$/.test(text)) {
        return String(moveEdge(+text, moves, local === 'row' ? 'row' : 'column'));
      }
    }
    if (local === 'dataRef' && attributes.has('sheet')) {
      const sheet = references.find(utils.xmlDecode(attributes.get('sheet')), own);
      if (!sheet) return DROP;
      attributes.set('sheet', utils.xmlEncode(sheet.name));
      const range = attributes.has('ref') && moveReference(attributes.get('ref'), sheet.moves);
      if (range === undefined) return DROP;
      if (range) attributes.set('ref', range);
    }
    ['linkedCell', 'listFillRange', 'link'].forEach(name => {
      if (attributes.has(name)) attributes.set(name, references.encoded(attributes.get(name), own));
    });
    if (FORMULAS.has(local) && text) return references.encoded(text, own);
    return undefined;
  });
};

// An element of a sheet, after its rows and columns moved and the sheets got other names. `own` is
// what `References` has of the sheet. Gives undefined if nothing is left
const followSheet = (xml, own, references) => {
  // a link goes with its cells
  if (/^<(?:\w+:)?hyperlinks\b/.test(xml)) {
    return own.cellMoves.length ? followParts(xml, {...own, moves: own.cellMoves}, references) : xml;
  }
  if (references.isSame) return xml;
  const {moves} = own;
  const root = rootOf(xml);
  if (root && root.local === 'colBreaks') return moveBreaks(xml, moves, 'column');
  if (root && root.local === 'rowBreaks') return moveBreaks(xml, moves, 'row');
  if (root && root.local === 'autoFilter' && moves.length) {
    const moved = moveCriteria(xml, moves);
    if (!moved) return undefined;
    return followParts(moved, own, references);
  }
  return followParts(xml, own, references);
};

// The place of a shape in a sheet: <xdr:from> and <xdr:to>. A shape whose rows are all gone stays, without
// a height
const moveAnchor = (xml, moves) => {
  if (!moves.length) return xml;
  let result = xml;
  // only the first of each: a shape can have others inside
  ['from', 'to'].forEach(name => {
    const open = new RegExp(`<((?:[\\w-]+:)?)${name}>`).exec(result);
    if (!open) return;
    const at = open.index + open[0].length;
    const end = result.indexOf(`</${open[1]}${name}>`, at);
    if (end < 0) return;
    const place = result
      .slice(at, end)
      .replace(
        /(<(?:[\w-]+:)?(row|col)>)(\d+)(?=<)/g,
        (_all, tag, axis, n) => tag + moveEdge(+n, moves, axis === 'row' ? 'row' : 'column')
      );
    result = result.slice(0, at) + place + result.slice(end);
  });
  return result;
};

module.exports = {DROP, DROP_PARENT, change, withoutRels, followSheet, moveAnchor};
