// Takes from a part of a file what oxcel does not have in its models, as {elements: [xml]}. Each
// element stands alone: it has the namespaces that it needs. The first may be the root itself, empty,
// with its attributes. An element that oxcel writes too is here without what it writes.
const {childrenOf, rootOf, innerOf, tagOf, scopeOf, alone, localOf, nodeAt, indexes} = require('./xml');
const {OWN, DROP, OWN_EXTENSIONS, PLAIN_EXTENSION} = require('./rules');

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const NONE = [];
const NO_VALUES = {};

const isSpace = name => name === 'xmlns' || name.startsWith('xmlns:');

// AlternateContent goes where its content goes
const slotOf = (text, node, depth = 0) => {
  if (node.local !== 'AlternateContent' || depth > 5) return node.local;
  for (const branch of innerOf(text, node)) {
    const [first] = innerOf(text, branch);
    if (first) return slotOf(text, first, depth + 1);
  }
  return node.local;
};

// The ids of rels in an element
const relIdsOf = (xml, prefixes) => {
  const ids = [];
  const next = /\s([\w.-]+):[\w.-]+\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  for (let match = next.exec(xml); match; match = next.exec(xml)) {
    const value = match[2] === undefined ? match[3] : match[2];
    if (prefixes.has(match[1]) && value) ids.push(value);
  }
  return ids;
};

// `r:id`, that may have another prefix in the file
const isRelId = (name, known) => name.endsWith(':id') && known.includes('r:id');

// true if a rule knows all of these
const hasOnly = (attributes, {keys = NONE, known = NONE, written = NO_VALUES}) => {
  const names = Object.keys(attributes);
  for (let i = 0; i < names.length; i++) {
    const key = names[i];
    const isKnown =
      known.includes(key) ||
      keys.includes(key) ||
      written[key] === attributes[key] ||
      isSpace(key) ||
      isRelId(key, known) ||
      localOf(key) === 'Ignorable';
    if (!isKnown) return false;
  }
  return true;
};

// True if all that an element has is in the models. It is a quick look, for files have many elements and few
// with more, so false only says that somebody has to look again
const isKnown = (index, k, rule) => {
  if (rule === OWN || rule === DROP) return true;
  if (!rule || rule.text !== undefined) return false;
  // not there for the ones in `own`, see ./xml.js
  if (!index.nodes[k]) return false;
  const {name, attributes} = index.nodes[k];
  if (!hasOnly(attributes, rule)) return false;
  const {children = {}} = rule;
  let selections = 0;
  let active = 'topLeft';
  for (let child = k + 1; child < index.next[k]; child = index.next[child]) {
    // a prefix is for others
    if (!isKnown(index, child, children[index.names[child]])) return false;
    // see _selections
    if (name === 'sheetView' && index.names[child] === 'selection') {
      const {sqref = 'A1', activeCell = 'A1', pane = 'topLeft'} = index.nodes[child].attributes;
      if (++selections > 1 || sqref !== activeCell || pane !== active) return false;
    } else if (name === 'sheetView' && index.names[child] === 'pane') {
      const {activePane = 'topLeft', state} = index.nodes[child].attributes;
      if (state === 'frozenSplit') return false;
      active = activePane;
    }
  }
  return true;
};

// `isKept(ids)` is false if the package does not have what the rels point to. `lost(name)` hears
// about each element that has to go because of that
class Capture {
  constructor(text, {main, isKept = () => true, lost = () => {}, ignored = []}) {
    this.text = text;
    this.main = main;
    this.isKept = isKept;
    this.lost = lost;
    this.ignored = new Set(ignored);
  }

  _hasRels(xml, scope) {
    const prefixes = new Set();
    scope.spaces.forEach((uri, prefix) => uri === REL && prefixes.add(prefix));
    return this.isKept(relIdsOf(xml, prefixes));
  }

  // an element that is not in the models
  _whole(node, scope) {
    const {text} = this;
    const inner = scopeOf(node.attributes, scope);
    const xml = text.slice(node.start, node.end);
    // the rows go where this is
    if (xml.includes('<sheetData')) return undefined;
    if (node.local === 'extLst') return this._extensions(node, scope);
    if (!this._hasRels(xml, inner)) {
      this.lost(slotOf(text, node));
      return undefined;
    }
    return tagOf(node.name, alone(xml, node, scope, this.main), node.isEmpty ? '' : text.slice(node.open, node.close));
  }

  // some of them may be in the models, or need a part that is not there
  _extensions(node, scope) {
    const {text} = this;
    const inner = scopeOf(node.attributes, scope);
    const kept = innerOf(text, node).map(item => {
      const xml = text.slice(item.start, item.end);
      const uri = item.attributes.get('uri');
      if (uri && OWN_EXTENSIONS.has(uri.toUpperCase())) return '';
      if (!item.isEmpty && PLAIN_EXTENSION.test(text.slice(item.open, item.close))) return '';
      if (this._hasRels(xml, scopeOf(item.attributes, inner))) {
        return tagOf(
          item.name,
          alone(xml, item, inner, this.main),
          item.isEmpty ? '' : text.slice(item.open, item.close)
        );
      }
      this.lost('extLst', xml);
      return '';
    });
    const content = kept.join('');
    return content && tagOf(node.name, new Map(), content);
  }

  // the panes and the cells that are selected in them, if there is more than the model has
  _selections(node) {
    const {text} = this;
    const parts = innerOf(text, node).filter(({local}) => local === 'pane' || local === 'selection');
    const selections = parts.filter(({local}) => local === 'selection');
    const isPlain = ({attributes}) => (attributes.get('sqref') || 'A1') === (attributes.get('activeCell') || 'A1');
    const isUnfrozen = ({local, attributes}) => local === 'pane' && attributes.get('state') === 'frozenSplit';
    const [pane] = parts.filter(({local}) => local === 'pane');
    const activePane = (pane && pane.attributes.get('activePane')) || 'topLeft';
    const isActive = ({attributes}) => (attributes.get('pane') || 'topLeft') === activePane;
    const isUsual =
      selections.length < 2 && selections.every(item => isPlain(item) && isActive(item)) && !parts.some(isUnfrozen);
    return isUsual ? '' : parts.map(({start, end}) => text.slice(start, end)).join('');
  }

  // the rest of an element that is in the models, or undefined if there is no rest
  _rest(node, rule, scope) {
    const {text} = this;
    const inner = scopeOf(node.attributes, scope);
    if (rule.needs && !node.attributes.has(rule.needs)) return undefined;
    const {keys = [], known = [], written = {}, children = {}} = rule;
    let hasMore = false;
    const attributes = new Map();
    node.attributes.forEach((value, name) => {
      if (isSpace(name) || localOf(name) === 'Ignorable') return;
      if (keys.includes(name)) attributes.set(name, value);
      if (known.includes(name) || keys.includes(name) || written[name] === value || isRelId(name, known)) return;
      if (name.includes(':') && !this._hasRels(` ${name}="${value}"`, inner)) {
        this.lost(node.local);
        return;
      }
      attributes.set(name, value);
      hasMore = true;
    });
    if (rule.text !== undefined) {
      const own = text.slice(node.open, node.close);
      // it takes the place of the one of oxcel, that has no prefix
      return own === rule.text ? undefined : tagOf(node.local, attributes, own);
    }

    let content = node.local === 'sheetView' ? this._selections(node) : '';
    innerOf(text, node).forEach(child => {
      const own = this._child(child, children[child.local], inner);
      if (own) content += own;
    });
    if (!hasMore && !content) return undefined;
    const spaces = alone(tagOf(node.name, attributes, content), {attributes}, inner, this.main);
    return tagOf(node.name, spaces, content);
  }

  _child(node, rule, scope) {
    if (rule === OWN || rule === DROP) return undefined;
    return rule ? this._rest(node, rule, scope) : this._whole(node, scope);
  }

  elements(rule) {
    const {text} = this;
    const root = rootOf(text);
    if (!root) return [];
    const scope = scopeOf(root.attributes);
    const index = indexes.get(text);
    const ownRule = {...rule, children: {}};
    const own =
      index && hasOnly(index.nodes[0].attributes, ownRule)
        ? undefined
        : this._rest(
            {name: root.name, local: root.local, attributes: root.attributes, isEmpty: true},
            ownRule,
            {spaces: new Map(), ignorable: new Set()}
          );
    const list = own ? [own] : [];
    const add = node => {
      const slot = slotOf(text, node);
      if (this.ignored.has(slot)) return;
      const next = rule.children[node.local];
      const xml = this._child(
        node,
        node.local === 'AlternateContent' && slot !== 'AlternateContent' && slot !== 'absPath' ? undefined : next,
        scope
      );
      if (xml) list.push(xml);
    };
    if (index) {
      for (let k = 1; k < index.next[0]; k = index.next[k]) {
        if (!isKnown(index, k, rule.children[index.names[k]])) add(nodeAt(text, index, k));
      }
    } else {
      innerOf(text, root).forEach(add);
    }
    return list;
  }
}

// The namespace and the elements at the top of a part
const topOf = text => {
  const root = rootOf(text);
  if (!root) return undefined;
  return {
    root,
    uri: root.get(root.name.includes(':') ? `xmlns:${root.name.split(':')[0]}` : 'xmlns'),
    // those with one of these names
    find(names) {
      const index = indexes.get(text);
      if (!index) return innerOf(text, root).filter(({local}) => names.includes(local));
      const found = [];
      for (let k = 1; k < index.next[0]; k = index.next[k]) {
        if (names.includes(localOf(index.names[k]))) found.push(nodeAt(text, index, k));
      }
      return found;
    },
  };
};

// True if the rule knows all of a part, and false if it does not or if nobody can say so in a moment
const isAllKnown = (text, rule) => {
  const index = indexes.get(text);
  return !!index && isKnown(index, 0, rule);
};

const capture = (text, rule, options) => new Capture(text, options).elements(rule);

module.exports = {capture, isKnown, isAllKnown, topOf, slotOf, relIdsOf, childrenOf, REL};
