// Puts what capture.js took from a part into the part that oxcel writes in its place
const lazy = require('../../utils/lazy')({
  Xml: () => require('./xml'),
  Rules: () => require('./rules'),
  Capture: () => require('./capture'),
  Same: () => require('./same'),
});

const isSpace = name => name === 'xmlns' || name.startsWith('xmlns:');
const prefixOf = name => (name.includes(':') ? name.split(':')[0] : '');

class Merge {
  // `scope` is that of the root of the new part. What the kept elements need goes there
  constructor(rootAttributes) {
    this.root = rootAttributes;
    this.scope = lazy.Xml.scopeOf(rootAttributes);
  }

  // The namespaces that an element needs on its own, for the root has another meaning for the prefix
  _spaces(attributes) {
    const {spaces, ignorable} = this.scope;
    const rest = new Map();
    attributes.forEach((value, name) => {
      if (name.startsWith('xmlns:')) {
        const prefix = name.slice(6);
        if (!spaces.has(prefix)) {
          spaces.set(prefix, value);
          this.root.set(name, value);
        }
        if (spaces.get(prefix) === value) return;
      }
      rest.set(name, value);
    });
    const name = [...rest.keys()].find(key => lazy.Xml.localOf(key) === 'Ignorable');
    if (name) {
      const left = rest
        .get(name)
        .split(/\s+/)
        .filter(prefix => {
          if (rest.has(`xmlns:${prefix}`)) return true;
          ignorable.add(prefix);
          return false;
        });
      if (left.length) rest.set(name, left.join(' '));
      else rest.delete(name);
    }
    return rest;
  }

  finishRoot() {
    const {ignorable} = this.scope;
    if (!ignorable.size) return;
    const name = [...this.root.keys()].find(key => lazy.Xml.localOf(key) === 'Ignorable') || 'mc:Ignorable';
    this.root.set(name, [...ignorable].join(' '));
  }

  _whole(text, node) {
    return lazy.Xml.tagOf(node.name, this._spaces(node.attributes), node.isEmpty ? '' : text.slice(node.open, node.close));
  }

  _attributes(attributes, kept, rule) {
    const own = this._spaces(kept.attributes);
    const {keys = [], known = [], soft = []} = rule;
    own.forEach((value, name) => {
      if (isSpace(name) || lazy.Xml.localOf(name) === 'Ignorable' || keys.includes(name) || known.includes(name)) return;
      // the prefix means something else here
      if (name.includes(':') && own.has(`xmlns:${prefixOf(name)}`)) return;
      if (soft.includes(name) && attributes.has(name)) return;
      attributes.set(name, value);
    });
  }

  // The selected cells, if the panes and the active cell are those of the file
  _selections(items, text, nodes) {
    const own = nodes.filter(({local}) => local === 'pane' || local === 'selection');
    if (!own.length) return items;
    const of = (list, name) => list.filter(({node}) => node && node.local === name).map(({node}) => node.attributes);
    const kept = own.map(node => ({node}));
    const [pane] = of(items, 'pane');
    const [keptPane] = of(kept, 'pane');
    const isSplit = attributes => attributes && (+attributes.get('xSplit') || +attributes.get('ySplit'));
    const isSame =
      !isSplit(pane) === !isSplit(keptPane) &&
      (!pane || !keptPane || ['xSplit', 'ySplit'].every(name => +(pane.get(name) || 0) === +(keptPane.get(name) || 0)));
    if (isSame && pane && keptPane && pane.get('state') === 'frozen' && keptPane.get('state') === 'frozenSplit') {
      // there was a split before, and it comes back if the user takes the frozen panes away
      const item = items.find(({node}) => node && node.local === 'pane');
      item.xml = lazy.Xml.tagOf(item.node.name, new Map(pane).set('state', 'frozenSplit'), '');
    }
    const [selection] = of(items, 'selection');
    const active = attributes => attributes.get('activeCell') || 'A1';
    const name = attributes => attributes.get('pane') || 'topLeft';
    const isActive =
      !selection ||
      of(kept, 'selection').some(item => name(item) === name(selection) && active(item) === active(selection)) ||
      // the file has none for this pane, and then it is this one
      (active(selection) === 'A1' && !of(kept, 'selection').some(item => name(item) === name(selection)));
    if (!isSame || !isActive) return items;
    const others = items.filter(({node}) => !node || node.local !== 'selection');
    const at = others.findIndex(({node}) => node && node.local === 'pane') + 1;
    const xml = own
      .filter(({local}) => local === 'selection')
      .map(node => ({slot: 'selection', xml: this._whole(text, node)}));
    return [...others.slice(0, at), ...xml, ...others.slice(at)];
  }

  _insert(items, item, order = []) {
    const rank = slot => {
      const at = order.indexOf(slot);
      if (at >= 0) return at;
      return slot === 'extLst' ? order.length : order.length - 0.5;
    };
    const own = rank(item.slot);
    let at = items.length;
    while (at > 0 && rank(items[at - 1].slot) > own) at--;
    items.splice(at, 0, item);
  }

  // `out` and `kept` are {text, node}. Gives the attributes and the content of the new element
  merge(out, kept, rule) {
    const attributes = new Map(out.node.attributes);
    this._attributes(attributes, kept, rule);
    return {attributes, content: this.content(out, kept.text, lazy.Xml.innerOf(kept.text, kept.node), rule)};
  }

  content({text, node}, keptText, keptNodes, rule) {
    if (!keptNodes.length) return node.isEmpty ? '' : text.slice(node.open, node.close);
    const {children = {}, order} = rule;
    let items = lazy.Xml.innerOf(text, node).map(child => ({
      slot: lazy.Capture.slotOf(text, child),
      node: child,
      text,
      xml: text.slice(child.start, child.end),
    }));
    const places = new Map();
    if (node.local === 'sheetView') items = this._selections(items, keptText, keptNodes);
    const all = new lazy.Same(items);
    const slots = new Set(items.filter(item => item.node).map(({slot}) => slot));
    keptNodes.forEach(child => {
      const next = children[child.local];
      if (next === lazy.Rules.OWN || next === lazy.Rules.DROP) return;
      const place = places.get(child.local) || 0;
      places.set(child.local, place + 1);
      if (!next) {
        this._add(items, slots, keptText, child, order);
        return;
      }
      const same = all.of(child, next, place);
      same.forEach(item => {
        if (next.text !== undefined) {
          item.xml = this._whole(keptText, child);
          return;
        }
        const own = lazy.Xml.rootOf(item.xml);
        const {attributes, content} = this.merge(
          {text: item.xml, node: own},
          {text: keptText, node: child, attributes: child.attributes},
          next
        );
        item.xml = lazy.Xml.tagOf(own.name, attributes, content);
      });
      if (!same.length && next.isAlone) {
        this._insert(items, {slot: child.local, xml: this._whole(keptText, child)}, order);
      }
    });
    return items.map(({xml}) => xml).join('');
  }

  _add(items, slots, text, node, order) {
    const slot = lazy.Capture.slotOf(text, node);
    const other = slot === 'extLst' && items.find(item => item.slot === 'extLst');
    if (!other) {
      // what oxcel writes too, it knows better
      if (slot !== 'ext' && slots.has(slot)) return;
      this._insert(items, {slot, xml: this._whole(text, node)}, order);
      return;
    }
    // one list for all the extensions
    const list = lazy.Xml.rootOf(other.xml);
    const more = lazy.Xml.innerOf(text, node);
    const uris = new Set(more.map(({attributes}) => (attributes.get('uri') || '').toUpperCase()));
    // the same one from oxcel is only a default
    const own = lazy.Xml.innerOf(other.xml, list).filter(
      ({attributes}) => !uris.has((attributes.get('uri') || '').toUpperCase())
    );
    const content =
      own.map(({start, end}) => other.xml.slice(start, end)).join('') +
      more.map(child => this._whole(text, child)).join('');
    other.xml = lazy.Xml.tagOf(list.name, list.attributes, content);
  }
}

// `elements` is what `capture` gives, but the root may be missing
const merge = (text, elements, rule) => {
  if (!elements || !elements.length) return text;
  const root = lazy.Xml.rootOf(text);
  if (!root) return text;
  const attributes = new Map(root.attributes);
  const merger = new Merge(attributes);
  const items = elements.map(xml => ({xml, node: lazy.Xml.rootOf(xml)})).filter(({node}) => node);
  if (items.length && items[0].node.local === root.local) {
    merger._attributes(attributes, items.shift().node, rule);
  }
  const kept = items.map(({xml}) => xml).join('');
  const nodes = items.length ? lazy.Xml.innerOf(`<x>${kept}</x>`, {open: 3, close: 3 + kept.length}) : [];
  const content = merger.content({text, node: root}, `<x>${kept}</x>`, nodes, rule);
  merger.finishRoot();
  return text.slice(0, root.start) + lazy.Xml.tagOf(root.name, attributes, content) + text.slice(root.end);
};

module.exports = {merge};
