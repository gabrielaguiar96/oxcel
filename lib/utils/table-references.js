// References to a table by name: Sales, Sales[Amount], Sales[[#This Row],[Amount]:[Price]]
const LOST = '#REF!';

const FIRST = /[a-z_\\\u0080-\uffff]/i;
const PART = /[\w.\\?\u0080-\uffff]/;

// the end of what starts with [ at `from`, or -1. In it, ' comes before a sign that is a part of a name
const endOfBrackets = (formula, from) => {
  let depth = 0;
  for (let i = from; i < formula.length; i++) {
    const sign = formula[i];
    if (sign === '\'') i++;
    else if (sign === '[') depth++;
    else if (sign === ']' && --depth === 0) return i + 1;
  }
  return -1;
};

const unescape = name => name.replace(/'(.)/gs, '$1').toLowerCase();
const escape = name => name.replace(/['#[\]@]/g, '\'$&');

// The text in the brackets without the columns that are gone, or undefined if none of them is left
const dropFrom = (text, {before, names, lost}) => {
  if (!text.includes('[')) return !text.startsWith('#') && lost.has(unescape(text.replace(/^@/, ''))) ? undefined : text;
  const parts = [];
  for (let i = text.indexOf('['); i >= 0; i = text.indexOf('[', i)) {
    const end = endOfBrackets(text, i);
    if (end < 0) return text;
    parts.push({start: i, end, name: text.slice(i + 1, end - 1)});
    i = end;
  }
  const columns = parts.filter(({name}) => !name.startsWith('#'));
  if (!columns.some(({name}) => lost.has(unescape(name)))) return text;
  if (columns.length < 2) return undefined;
  // a range of columns gets smaller
  const [first, last] = [columns[0], columns[columns.length - 1]];
  const ends = [first, last].map(({name}) => before.get(unescape(name)));
  if (ends.includes(undefined)) return text;
  const [from, to] = ends[0] <= ends[1] ? ends : [ends[1], ends[0]];
  const left = names.slice(from, to + 1).filter(name => !lost.has(name.toLowerCase()));
  if (!left.length) return undefined;
  return `${text.slice(0, first.start)}[${escape(left[0])}]:[${escape(left[left.length - 1])}]${text.slice(last.end)}`;
};

// a text, the name of a sheet, or a name of cells or a table, but not a function, a column of a table, or the row of the
// formula itself in one
const NAME = new RegExp(
  [
    '"[^"]*"|\'[^\']*\'|(?:^|[^\\w.\\\\?[\\u0080-\\uffff])',
    '([a-z_\\\\\\u0080-\\uffff][\\w.\\\\?\\u0080-\\uffff]*)(?![\\w.\\\\?(!\\u0080-\\uffff])',
    '(\\[(?:@|\\[?#This Row))?',
  ].join(''),
  'gi'
);

const NONE = [];

// the names in a formula, in small letters
const namesIn = formula => {
  let names;
  NAME.lastIndex = 0;
  for (let match = NAME.exec(formula); match; match = NAME.exec(formula)) {
    const [, name, isOwnRow] = match;
    if (name && !isOwnRow) (names || (names = [])).push(name.toLowerCase());
  }
  return names || NONE;
};

// `tables` is a Map: the displayName in small letters => undefined if the table is gone, or
// a list of {names, before, lost}, one after the other: its columns before, the place of each, and a Set of those that
// are gone
const dropTableReferences = (formula, tables) => {
  let text = '';
  let from = 0;
  let i = 0;
  while (i < formula.length) {
    const sign = formula[i];
    if (sign === '"' || sign === '\'') {
      const end = formula.indexOf(sign, i + 1);
      i = end < 0 ? formula.length : end + 1;
    } else if (sign === '[') {
      const end = endOfBrackets(formula, i);
      i = end < 0 ? formula.length : end;
    } else if (FIRST.test(sign)) {
      let end = i + 1;
      while (end < formula.length && PART.test(formula[end])) end++;
      const name = formula.slice(i, end).toLowerCase();
      const next = formula[end];
      // not a function, a sheet, a name of another workbook, or a column: $T$1 and T:T
      const isColumn = /^[a-z]{1,3}$/.test(name) && [formula[i - 1], next].some(near => near === '$' || near === ':');
      if (tables.has(name) && !isColumn && next !== '(' && next !== '!' && formula[i - 1] !== '!') {
        const table = tables.get(name);
        const until = next === '[' ? endOfBrackets(formula, end) : end;
        const inside = until > end ? formula.slice(end + 1, until - 1) : '';
        const drop = (left, loss) => (left === undefined ? undefined : dropFrom(left, loss));
        const now = table ? table.reduce(drop, inside) : undefined;
        if (until > 0 && now !== inside) {
          text += formula.slice(from, i) + (now === undefined ? LOST : `${formula.slice(i, end)}[${now}]`);
          from = until;
        }
        i = until < 0 ? formula.length : until;
      } else {
        i = end;
      }
    } else if (PART.test(sign)) {
      // a number, or a name that starts with one
      while (i < formula.length && PART.test(formula[i])) i++;
    } else {
      i++;
    }
  }
  return from ? text + formula.slice(from) : formula;
};

module.exports = {dropTableReferences, namesIn};
