// What is kept from a file talks about sheets by their name, and about cells by their address. This
// follows both: a sheet may have another name now, or be gone, and its rows may have moved.
const utils = require('../../utils/utils');
const {moveReference} = require('./moves');

// A sheet and what comes after it. With a limit, or a long text with no name in it takes minutes
const SHEET = /'((?:[^']|''){1,255})'!|([^\s'"!(),;:*+\-/^&=<>[\]{}#]{1,255})!/g;
// B2, B2:C3, B:C or 2:3
const CELL = '\\$?[A-Z]{1,3}\\$?\\d{1,7}';
const LINES = '\\$?[A-Z]{1,3}:\\$?[A-Z]{1,3}|\\$?\\d{1,7}:\\$?\\d{1,7}';
const RANGE = new RegExp(`(?:${CELL}(?::${CELL})?|${LINES})(?![\\w.(])`, 'iy');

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

  // a formula where each reference has its sheet
  formula(text, own) {
    let isLost = false;
    let result = '';
    let at = 0;
    SHEET.lastIndex = 0;
    for (let match = SHEET.exec(text); match; match = SHEET.exec(text)) {
      const [all, quoted, plain] = match;
      const name = quoted === undefined ? plain : quoted.replace(/''/g, '\'');
      result += text.slice(at, match.index);
      at = match.index + all.length;
      // of another workbook, an error, or a range of sheets
      if (/[[\]:]/.test(name) || (plain && match.index && ']#:'.includes(text[match.index - 1]))) {
        result += all;
        continue;
      }
      const sheet = this.find(name, own);
      if (!sheet) {
        isLost = true;
        break;
      }
      result += sheet.name.toLowerCase() === name.toLowerCase() ? all : `'${sheet.name.replace(/'/g, '\'\'')}'!`;
      if (sheet.moves.length) {
        RANGE.lastIndex = at;
        const range = RANGE.exec(text);
        if (range) {
          result += moveReference(range[0], sheet.moves) || '#REF!';
          at += range[0].length;
        }
      }
      SHEET.lastIndex = at;
    }
    // Excel does the same when a sheet is deleted
    return isLost ? '#REF!' : result + text.slice(at);
  }

  // the same for a formula in XML
  encoded(text, own) {
    if (this.isSame) return text;
    const formula = utils.xmlDecode(text);
    const result = this.formula(formula, own);
    return result === formula ? text : utils.xmlEncode(result);
  }
}

module.exports = {References};
