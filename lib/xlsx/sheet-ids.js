// The ids of the rels that a sheet speaks of: r:id="rId1"
const ID = ':id';
const QUOTE = 34;
const EQUALS = 61;
const UNUSUAL = /:id\s*=\s*(?:"([^"]+)"|'([^']+)')/y;

// If the rels have all of these ids. A sheet can have thousands of links, that nearly always are in the order of their
// rels, and then nothing is made but the ids
const hasAll = (text, rels) => {
  let known;
  let next = 0;
  for (let at = text.indexOf(ID); at >= 0; at = text.indexOf(ID, at + ID.length)) {
    const from = at + ID.length + 2;
    let id;
    if (text.charCodeAt(from - 2) === EQUALS && text.charCodeAt(from - 1) === QUOTE) {
      const end = text.indexOf('"', from);
      if (end < 0) return true;
      id = text.slice(from, end);
    } else {
      UNUSUAL.lastIndex = at;
      const match = UNUSUAL.exec(text);
      id = match && (match[1] || match[2]);
    }
    if (id) {
      if (next < rels.length && rels[next].Id === id) {
        next++;
      } else {
        if (!known) known = new Set(rels.map(({Id}) => Id));
        if (!known.has(id)) return false;
      }
    }
  }
  return true;
};

module.exports = {hasAll};
