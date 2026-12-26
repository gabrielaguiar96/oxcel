const utils = require('../../../utils/utils');

// what a note without an author has in the file
const NOBODY = 'Author';

// The authors of the notes of a sheet. Each note has the number of its author
class Authors {
  constructor() {
    this.ids = new Map();
  }

  // `kept` is what came with the file. The author of a conversation is its number
  idOf({note, kept = {}}) {
    const {author: own = note && note.author} = kept;
    const author = (own && String(own)) || NOBODY;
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
