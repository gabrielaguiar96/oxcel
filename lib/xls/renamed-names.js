// The names of an .xls that got a line before them, like _TAX2010, and that something may still call by
// the old name. Only a file with such a name needs this

const INDIRECT = /\bINDIRECT\(/i;
const LITERALS = /"((?:[^"]|"")*)"/g;

// all the texts in a list of lists and objects
const textsIn = function*(value) {
  if (typeof value === 'string') yield value;
  else if (value && typeof value === 'object') for (const one of Object.values(value)) yield* textsIn(one);
};

const each = function*(texts) {
  for (let i = 0; i < texts.length; i++) yield texts.get(i);
};

// How many of `renamed` a text of the file still calls by the old name: one in a formula with INDIRECT,
// or one of a cell if there is such a formula, for it may take the text from there. `strings` and those
// of `sheets` are what the engine gives
const calledInTexts = ({renamed, names}, strings, sheets) => {
  const old = new Set(renamed.map(([name]) => name));
  const found = new Set();
  const look = text => {
    // the sheet may be before it
    const name = text.slice(text.lastIndexOf('!') + 1).trim().toLowerCase();
    if (old.has(name)) found.add(name);
  };
  let isUsed = false;
  const lookIn = formula => {
    if (!INDIRECT.test(formula)) return;
    isUsed = true;
    // the engine gives some of them as they are in XML
    for (const [, text] of formula.replace(/&quot;/g, '"').matchAll(LITERALS)) look(text);
  };
  for (const [, , , , formula] of names) if (formula) lookIn(formula);
  for (const {cells, more} of sheets) {
    // most sheets have none
    if (INDIRECT.test(cells.formulas.text)) for (const formula of each(cells.formulas)) lookIn(formula);
    for (const formula of textsIn([more.validations, more.conditions])) lookIn(formula);
  }
  if (isUsed) {
    for (const texts of [strings, ...sheets.map(({cells}) => cells.strings)]) {
      for (const text of each(texts)) look(text);
    }
  }
  return found.size;
};

module.exports = {calledInTexts};
