// Excel repairs a file, or refuses it, if the name of a table is not valid or is there twice.
// Upper and lower case are the same for it.
const MAX_LENGTH = 255;

// letters, digits, _ . and \ are valid
const INVALID = /[^\w.\\\u0080-\uffff]|\s/g;
const FIRST = /^[a-z_\\\u0080-\uffff]/i;
// B2, R1C1, R and C are cells, rows or columns
const REFERENCE = /^([a-z]{1,3}\d{1,7}|r\d*(c\d*)?|c\d*)$/i;

const PLAIN = /^[a-z_\\][\w.\\]{0,254}$/i;

const toValid = name => {
  if (PLAIN.test(name) && !REFERENCE.test(name)) return `${name}`;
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

const lowerNameOf = table => `${table.displayName}`.toLowerCase();

const isThere = own => {
  const {worksheet, table} = own;
  const {tables, workbook, id} = worksheet;
  if (workbook._worksheets[id] !== worksheet) return false;
  // a table that got another name is still under the old one
  return tables[table.name] === own || Object.keys(tables).some(key => tables[key] === own);
};

// `_tableNames` of a workbook has lists of the tables with a name, by the name in lower case. A table may be there
// that is gone by now, or that has another name
const findAll = workbook => {
  const names = new Map();
  workbook.worksheets.forEach(({tables}) =>
    Object.keys(tables).forEach(key => {
      const name = lowerNameOf(tables[key]);
      if (names.has(name)) names.get(name).push(tables[key]);
      else names.set(name, [tables[key]]);
    })
  );
  workbook._tableNames = names;
  return names;
};

// The name for `table` that no other table of the workbook has. To look at all of them each time would take long
// for a workbook with many
const uniqueFor = (table, name) => {
  const {worksheet} = table;
  const {workbook, tables} = worksheet;
  let names = workbook._tableNames || findAll(workbook);
  const lower = name.toLowerCase();
  if (!names.has(lower)) {
    names.set(lower, [table]);
    return name;
  }
  // a new table takes the place of the one with the same name in the same sheet
  const replaced = tables[table.table.name];
  const isOther = other => other !== table && other !== replaced;
  const isOld = key => names.get(key).some(other => lowerNameOf(other) !== key || !isThere(other));
  const has = key => {
    if (names.has(key) && isOld(key)) names = findAll(workbook);
    return names.has(key) && names.get(key).some(isOther);
  };
  const unique = toUnique(name, {has});
  names.set(unique.toLowerCase(), [table]);
  return unique;
};

// for tables that come without a check, as those of a model
const forget = workbook => {
  workbook._tableNames = undefined;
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

module.exports = {toValid, toUnique, uniqueFor, forget, setFileNames};
