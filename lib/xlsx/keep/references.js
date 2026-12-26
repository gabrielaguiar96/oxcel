// What is kept from a file talks about sheets by their name, and about cells by their address. This
// follows both: a sheet may have another name now, or be gone, and its rows may have moved.
const lazy = require('../../utils/lazy')({
  utils: () => require('../../utils/utils'),
  References: () => require('../../utils/references'),
  FormerNames: () => require('../../doc/former-names'),
});

// A text, that stays as it is, or a sheet and the ! after it. With a limit, or a long text with no name in it
// takes minutes
const SHEET = /"[^"]*"|'((?:[^']|''){1,255})'!|([^\s'"!(),;:*+\-/^&=<>[\]{}#]{1,255})!/g;

const NO_MOVES = [];

class References {
  // `worksheets` are the models that are written, and `preserved` is that of the workbook
  constructor(worksheets, preserved) {
    this.origins = new Map();
    this.sheets = new Map();
    worksheets.forEach(({id, name, preserved: own}) => {
      const {sheetName: origin, moves = NO_MOVES, cellMoves = NO_MOVES} = own || {};
      const sheet = {id, name, origin, moves, cellMoves};
      this.sheets.set(name.toLowerCase(), sheet);
      if (sheet.origin === undefined) return;
      const key = sheet.origin.toLowerCase();
      // of two copies, the one that has the name still
      if (!this.origins.has(key) || name === sheet.origin) this.origins.set(key, sheet);
    });
    const {sheetNames = []} = preserved || {};
    const isSameSheet = name => (this.origins.get(name.toLowerCase()) || {}).name === name;
    this.isSame =
      !!preserved &&
      sheetNames.every(isSameSheet) &&
      [...this.sheets.values()].every(
        ({name, origin, moves}) => (origin === undefined || origin === name) && !moves.length
      );
  }

  // The sheet that has this name in the file. `own` is the sheet that asks: a copy is about itself
  find(name, own) {
    const key = name.toLowerCase();
    if (own && own.origin !== undefined && own.origin.toLowerCase() === key) return own;
    return this.origins.get(key) || this.sheets.get(key);
  }

  sheetOf(name) {
    return this.sheets.get(name.toLowerCase());
  }

  // A formula after the rows and columns of the sheets moved. A cell without a sheet is one of `own`
  _moved(text, own) {
    const formula = lazy.References.parse(text);
    const result = formula.map(ref => {
      // null is for another workbook, or for some sheets
      const sheet = ref.sheet === undefined ? own : ref.sheet !== null && this.find(ref.sheet, own);
      return sheet ? sheet.moves.reduce((now, move) => now && now.splice(move), ref) : ref;
    });
    return result === formula ? text : result.text;
  }

  // a formula where each reference has its sheet and its cells
  formula(before, own) {
    const text = this._moved(before, own);
    let result = '';
    let at = 0;
    SHEET.lastIndex = 0;
    for (let match = SHEET.exec(text); match; match = SHEET.exec(text)) {
      const [all, quoted, plain] = match;
      const name = quoted === undefined ? plain : quoted.replace(/''/g, '\'');
      const previous = text[match.index - 1];
      // a text, or a sheet of another workbook, an error, or a range of sheets
      const isOther = name === undefined || /[[\]:]/.test(name) || (plain && match.index && ']#:'.includes(previous));
      if (!isOther) {
        const sheet = this.find(name, own);
        // Excel does the same when a sheet is deleted
        if (!sheet) return '#REF!';
        const isSame = sheet.name.toLowerCase() === name.toLowerCase();
        result += text.slice(at, match.index) + (isSame ? all : `'${sheet.name.replace(/'/g, '\'\'')}'!`);
        at = match.index + all.length;
      }
    }
    return result + text.slice(at);
  }

  // A link of a shape to a place in the workbook: '#Sheet!A1'. One to a sheet that is gone stays
  link(target, own) {
    if (this.isSame || !target.startsWith('#')) return target;
    return lazy.FormerNames.changeLink(target, name => (this.find(name, own) || {}).name);
  }

  // the same for a formula in XML
  encoded(text, own) {
    if (this.isSame) return text;
    const formula = lazy.utils.xmlDecode(text);
    const result = this.formula(formula, own);
    return result === formula ? text : lazy.utils.xmlEncode(result);
  }
}

module.exports = {References};
