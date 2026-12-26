// Finds the elements of the new part that are the same as a kept one. There may be thousands of both
class Same {
  constructor(items) {
    this.lists = new Map();
    this.indexes = new Map();
    items.forEach(item => {
      if (!item.node) return;
      const {local} = item.node;
      if (this.lists.has(local)) this.lists.get(local).push(item);
      else this.lists.set(local, [item]);
    });
  }

  _index(local, make) {
    if (!this.indexes.has(local)) this.indexes.set(local, make(this.lists.get(local)));
    return this.indexes.get(local);
  }

  // `place` is for the elements without keys: the first one is the same as the first one
  of({local, attributes}, {keys, isRange}, place) {
    const list = this.lists.get(local);
    if (!list) return [];
    if (!keys) return list.slice(place, place + 1);
    if (isRange) return this._within(local, attributes, keys);
    const keyOf = from => JSON.stringify(keys.map(key => from.get(key) || ''));
    const byKey = this._index(local, all => {
      const index = new Map();
      all.forEach(item => {
        const key = keyOf(item.node.attributes);
        if (index.has(key)) index.get(key).push(item);
        else index.set(key, [item]);
      });
      return index;
    });
    return byKey.get(keyOf(attributes)) || [];
  }

  _within(local, attributes, [firstKey, lastKey]) {
    const get = (from, key) => +(from.get(key) || 0);
    const sorted = this._index(local, all =>
      all
        .map(item => ({
          item,
          first: get(item.node.attributes, firstKey),
          last: get(item.node.attributes, lastKey),
        }))
        .sort((a, b) => a.first - b.first)
    );
    const [first, last] = [get(attributes, firstKey), get(attributes, lastKey)];
    let from = 0;
    let to = sorted.length;
    while (from < to) {
      const middle = (from + to) >> 1; // eslint-disable-line no-bitwise
      if (sorted[middle].first < first) from = middle + 1;
      else to = middle;
    }
    const found = [];
    for (; from < sorted.length && sorted[from].first <= last; from++) {
      if (sorted[from].last <= last) found.push(sorted[from].item);
    }
    return found;
  }
}

module.exports = Same;
