// Excel repairs a file, or refuses it, if the name of a table is not valid or is there twice.
// Upper and lower case are the same for it.
const MAX_LENGTH = 255;

// letters, digits, _ . and \ are valid
const INVALID = /[^\w.\\\u0080-\uffff]|\s/g;
const FIRST = /^[a-z_\\\u0080-\uffff]/i;
// B2, R1C1, R and C are cells, rows or columns
const REFERENCE = /^([a-z]{1,3}\d{1,7}|r\d*(c\d*)?|c\d*)$/i;

const toValid = name => {
  const valid = `${name}`.replace(INVALID, '_');
  return (FIRST.test(valid) && !REFERENCE.test(valid) ? valid : `_${valid}`).slice(0, MAX_LENGTH);
};

// `taken` is a Set of names in lower case. As Excel does, the second `name` is `name2`
const toUnique = (name, taken) => {
  let unique = name;
  for (let i = 2; taken.has(unique.toLowerCase()); i++) {
    unique = `${name.slice(0, MAX_LENGTH - `${i}`.length)}${i}`;
  }
  return unique;
};

// The names that the tables have in the file. Each table gets `fileNames` for that
const setFileNames = tables => {
  const names = new Set();
  const displayNames = new Set();
  tables.forEach(table => {
    const displayName = toUnique(toValid(table.displayName || table.name), displayNames);
    displayNames.add(displayName.toLowerCase());
    let name = `${table.name}`;
    if (name !== toValid(name) || names.has(name.toLowerCase())) name = toUnique(displayName, names);
    names.add(name.toLowerCase());
    table.fileNames = {name, displayName};
  });
};

module.exports = {toValid, toUnique, setFileNames};
