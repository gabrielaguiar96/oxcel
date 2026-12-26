// The tables and columns of a workbook that are gone. A formula says them by their names: Sales[Amount]. Excel repairs
// a file where a formula says one that is not there, so in the file it says #REF!. See SheetNames.look
const {toValid} = require('./table-names');

const keyOf = name => toValid(name).toLowerCase();
const lower = name => `${name}`.toLowerCase();
const namesOf = ({columns}) => (columns || []).map(({name}) => `${name}`);

// A loss is {table, names, lost, isGone}: the names of its columns before, and of those that are gone. With `isGone`
// all the table is gone. They are in the order of time, and are in the model of a workbook as they are
const addLoss = (losses = [], loss) => {
  // many scripts take the same table away and give it back
  const last = losses[losses.length - 1];
  return last && JSON.stringify(last) === JSON.stringify(loss) ? losses : [...losses, loss];
};

const lossOf = (table, lost) => {
  const names = namesOf(table.table || {});
  return {table: `${table.displayName}`, names, lost: lost || names, isGone: !lost};
};

// What a formula cannot say in a model of a workbook, for dropTableReferences, or undefined if that is nothing. If
// there is another table, column or name with the name of one that is gone, a formula is about that one
const findLosses = ({lostTables, worksheets, definedNames}) => {
  if (!lostTables || !lostTables.length) return undefined;
  const now = new Map();
  worksheets.forEach(({tables}) =>
    (tables || []).forEach(table =>
      now.set(keyOf(table.displayName || table.name), new Set(namesOf(table).map(lower)))
    )
  );
  const others = new Set((definedNames || []).map(({name}) => lower(name)));
  const found = new Map();
  lostTables.forEach(({table, names, lost, isGone}) => {
    const key = keyOf(table);
    if (others.has(key)) return;
    const columns = now.get(key);
    if (!columns && isGone) found.set(key, undefined);
    const left = lost.map(lower).filter(name => !columns || !columns.has(name));
    if (!left.length || (found.has(key) && !found.get(key))) return;
    const before = new Map(names.map((name, i) => [lower(name), i]));
    found.set(key, [...(found.get(key) || []), {names, before, lost: new Set(left)}]);
  });
  return found.size ? found : undefined;
};

module.exports = {addLoss, lossOf, findLosses};
