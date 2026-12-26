const utils = require('../../../utils/utils');

// what a note without an author has in the file
const NOBODY = 'Author';

// The authors of the notes of a sheet. Each note has the number of its author
class Authors {
  constructor() {
    this.ids = new Map();
  }

  idOf({note}) {
    const author = (note && note.author && String(note.author)) || NOBODY;
    if (!this.ids.has(author)) this.ids.set(author, this.ids.size);
    return this.ids.get(author);
  }

  get xml() {
    const names = [...this.ids.keys()].map(name => `<author>${utils.xmlEncode(name)}</author>`);
    return `<authors>${names.join('')}</authors>`;
  }
}

Authors.NOBODY = NOBODY;

module.exports = Authors;
