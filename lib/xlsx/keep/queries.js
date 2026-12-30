// The query that gave the data of a table. Excel repairs a file if the query does not know each column of
// the table, or if the name of its data is not where the data is
const lazy = require('../../utils/lazy')({
  utils: () => require('../../utils/utils'),
  colCache: () => require('../../utils/col-cache'),
  Range: () => require('../../doc/range'),
  Xml: () => require('./xml'),
});

// The name that Excel gives to the data of a query, to compare it
const nameOf = name => name.replace(/[^\p{L}\p{N}_.\\?]/gu, '_').replace(/^_/, '').toLowerCase();
const PLAIN = /^[\p{L}_][\p{L}\p{N}_.]*$/u;

const isTrue = value => value === '1' || value === 'true';
// a column that the query gives, and not the user
const isBound = attributes => !['0', 'false'].includes(attributes.get('dataBound')) || isTrue(attributes.get('rowNumbers'));
// Excel counts a column of the user whose formulas go down with the rows as one of the query
const isInside = attributes => isBound(attributes) || isTrue(attributes.get('fillFormulas'));

const FIELDS = 'queryTableFields';
const DELETED = 'queryTableDeletedFields';

const setCount = (attributes, name, count) => {
  if (count) attributes.set(name, String(count));
  else attributes.delete(name);
};

// The fields of a query for the columns of its table, that are [{id, field}] with the number of the field if they
// have one. Gives {text, fields, left, right}: `fields` has the number of each column, and `left` and `right` say
// how many columns at the sides are not of the query. Without `text`, no column of the query is there
const followFields = (text, columns) => {
  const {Xml} = lazy;
  const root = Xml.rootOf(text);
  const inner = root ? Xml.innerOf(text, root) : [];
  const refresh = inner.find(({local}) => local === 'queryTableRefresh');
  const parts = refresh ? Xml.innerOf(text, refresh) : [];
  const list = parts.find(({local}) => local === FIELDS);
  if (!list) return {text, fields: columns.map(({field}) => field), left: 0, right: 0};

  const known = new Map();
  const old = Xml.innerOf(text, list).map(node => {
    const attributes = new Map(node.attributes);
    const own = {node, attributes, id: +attributes.get('id')};
    known.set(own.id, own);
    return own;
  });
  let next = Math.max(+refresh.attributes.get('nextId') || 0, ...old.map(({id}) => id + 1));
  const taken = new Set();
  const now = columns.map(({id, field}) => {
    const own = known.get(field);
    if (own && !taken.has(own)) {
      taken.add(own);
      return own;
    }
    const attributes = new Map([['id', String(next)], ['dataBound', '0'], ['tableColumnId', String(id)]]);
    return {id: next++, attributes};
  });
  const fields = now.map(({id}) => id);
  if (!now.some(own => isBound(own.attributes))) return {fields: columns.map(() => undefined), left: 0, right: 0};
  if (now.length === old.length && now.every((own, i) => own === old[i])) {
    const [left, right] = ['Left', 'Right'].map(side => +refresh.attributes.get(`unboundColumns${side}`) || 0);
    return {text, fields, left, right};
  }
  const [left, right] = [now, [...now].reverse()].map(all => all.findIndex(({attributes}) => isInside(attributes)));

  const prefix = list.name.slice(0, -FIELDS.length);
  const contentOf = ({isEmpty, open, close}) => (isEmpty ? '' : text.slice(open, close));
  const listOf = (node, name, items) =>
    Xml.tagOf(prefix + name, new Map(node ? node.attributes : []).set('count', String(items.length)), items.join(''));
  const items = now.map(({node, attributes}) => Xml.tagOf(`${prefix}queryTableField`, attributes, node ? contentOf(node) : ''));
  // or they come back with the next answer
  const gone = old
    .filter(own => !taken.has(own) && isBound(own.attributes) && own.attributes.has('name'))
    .map(({attributes}) => Xml.tagOf(`${prefix}deletedField`, new Map([['name', attributes.get('name')]]), ''));
  const deleted = parts.find(({local}) => local === DELETED);
  if (deleted) gone.unshift(...Xml.innerOf(text, deleted).map(({start, end}) => text.slice(start, end)));
  // a sort says its columns by their place, and that was another one
  const content = parts
    .filter(({local}) => local !== DELETED && local !== 'sortState')
    .map(node => {
      if (node !== list) return text.slice(node.start, node.end);
      return listOf(list, FIELDS, items) + (gone.length ? listOf(deleted, DELETED, gone) : '');
    });
  const attributes = new Map(refresh.attributes).set('nextId', String(next));
  setCount(attributes, 'unboundColumnsLeft', left);
  setCount(attributes, 'unboundColumnsRight', right);
  const result = Xml.tagOf(refresh.name, attributes, content.join(''));
  return {text: text.slice(0, refresh.start) + result + text.slice(refresh.end), fields, left, right};
};

// Excel needs a name for the data in the sheet, that is the table without its totals and the columns at the sides
// that are not of the query. Gives the names with it
const followName = (names, text, {tableRef, totalsRow}, {left, right}, {sheetName, localSheetId}) => {
  const root = lazy.Xml.rootOf(text);
  const name = lazy.utils.xmlDecode((root && root.attributes.get('name')) || '');
  const {top, left: first, bottom, right: last} = lazy.colCache.decode(tableRef.includes(':') ? tableRef : `${tableRef}:${tableRef}`);
  const area = [top, first + left, bottom - (totalsRow ? 1 : 0), last - right];
  const {$range} = new lazy.Range(...area, sheetName);
  const key = nameOf(name);
  const own = names.find(entry => entry.localSheetId === localSheetId && nameOf(entry.name) === key);
  if (!own) {
    if (!PLAIN.test(name)) return names;
    return [...names, {name, localSheetId, ranges: [$range], attributes: {hidden: '1'}}];
  }
  const {ranges = [], formula} = own;
  if (!formula && ranges.length === 1 && new lazy.Range(ranges[0]).$range === $range) return names;
  return names.map(entry => (entry === own ? {...own, ranges: [$range], formula: undefined} : entry));
};

module.exports = {nameOf, followFields, followName};
