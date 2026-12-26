// Takes from a part of a file what oxcel does not have in its models, as {elements: [xml]}. Each
// element stands alone: it has the namespaces that it needs. The first may be the root itself, empty,
// with its attributes. An element that oxcel writes too is here without what it writes.
const {childrenOf, rootOf, innerOf, tagOf, scopeOf, alone, localOf} = require('./xml');
const {OWN, DROP, OWN_EXTENSIONS, PLAIN_EXTENSION} = require('./rules');

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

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
    const isKnown =
      selections.length < 2 && selections.every(item => isPlain(item) && isActive(item)) && !parts.some(isUnfrozen);
    return isKnown ? '' : parts.map(({start, end}) => text.slice(start, end)).join('');
  }

  // the rest of an element that is in the models, or undefined if there is no rest
  _rest(node, rule, scope) {
    const {text} = this;
    const inner = scopeOf(node.attributes, scope);
    const {keys = [], known = [], written = {}, children = {}} = rule;
    let hasMore = false;
    const attributes = new Map();
    node.attributes.forEach((value, name) => {
      if (isSpace(name) || localOf(name) === 'Ignorable') return;
      if (keys.includes(name)) attributes.set(name, value);
      if (known.includes(name) || keys.includes(name) || written[name] === value) return;
      if (name.includes(':') && !this._hasRels(` ${name}="${value}"`, inner)) {
        this.lost(node.local);
        return;
      }
      attributes.set(name, value);
      hasMore = true;
    });
    if (rule.text !== undefined) {
      const own = text.slice(node.open, node.close);
      return own === rule.text ? undefined : tagOf(node.name, attributes, own);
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
    const own = this._rest(
      {...root, isEmpty: true},
      {...rule, children: {}},
      {spaces: new Map(), ignorable: new Set()}
    );
    const list = own ? [own] : [];
    innerOf(text, root).forEach(node => {
      const slot = slotOf(text, node);
      if (this.ignored.has(slot)) return;
      const next = rule.children[node.local];
      const xml = this._child(
        node,
        node.local === 'AlternateContent' && slot !== 'AlternateContent' && slot !== 'absPath' ? undefined : next,
        scope
      );
      if (xml) list.push(xml);
    });
    return list;
  }
}

// The namespace and the elements at the top of a part
const topOf = text => {
  const root = rootOf(text);
  if (!root) return undefined;
  const {spaces} = scopeOf(root.attributes);
  const prefix = root.name.includes(':') ? root.name.split(':')[0] : '';
  return {root, uri: spaces.get(prefix), nodes: innerOf(text, root)};
};

const capture = (text, rule, options) => new Capture(text, options).elements(rule);

module.exports = {capture, topOf, slotOf, relIdsOf, childrenOf, REL};
