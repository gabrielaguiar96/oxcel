// for each sheet, and for all of a file
const MAX_CELLS = 1000;
const MAX_LISTED = 100000;

// The warning for a sheet that lacks a part, if the user wants what is left of a damaged file. See
// `allowIncomplete` in the README. It is the same for an .xls and an .xlsx

// `count` is at least how many things are not there: each cell of `cells`, and what has no known place.
// `cells` has the places of the first ones, and `lastCell` is the last one that was read
const warningOf = ({worksheet, part, count, cells = [], lastCell}) => ({
  feature: 'incomplete',
  worksheet,
  part,
  count,
  ...(lastCell && {lastCell}),
  ...(cells.length && {cells}),
  message:
    `The file is damaged or incomplete, and the sheet lacks at least ${count} ${count === 1 ? 'thing' : 'things'}` +
    `${lastCell ? `. The last cell that could be read is ${lastCell}` : ', and none of its cells could be read'}` +
    `${cells.length ? '. In the cells of the list, a value is null if it is not there, and a number has no number format, so it may be a date' : ''}`,
});

// The same for what is not in a sheet
const bookWarningOf = part => ({
  feature: 'incomplete',
  part,
  count: 1,
  message:
    'The file is damaged or incomplete, and lacks at least 1 thing that is not in a cell. It may be its properties, ' +
    'macros, pictures or documents of other programs. The warnings about the sheets say if they lack some of their cells',
});

// how many names a message has
const MAX_NAMES = 10;

// The same for the parts of an .xlsx that are not a sheet. Without `names` the end of the file is lost, and
// nobody knows if something else is
const partsWarningOf = names => ({
  feature: 'incomplete',
  ...(names.length && {part: names[0]}),
  count: names.length || 1,
  message: names.length
    ? `The file is damaged or incomplete, and these parts of it are not all there: ${names.slice(0, MAX_NAMES).join(', ')}` +
      `${names.length > MAX_NAMES ? `, and ${names.length - MAX_NAMES} more` : ''}. ` +
      'The warnings about the sheets say if they lack some of their cells'
    : 'The file is damaged or incomplete: it has no end. The parts that it has are whole, but others may not be there',
});

// These warnings, where all the lists together have no more than MAX_LISTED cells
const shorten = warnings => {
  let left = MAX_LISTED;
  return warnings.map(warning => {
    const {cells = []} = warning;
    const room = left;
    left = Math.max(0, left - cells.length);
    return cells.length > room ? {...warning, cells: cells.slice(0, room)} : warning;
  });
};

module.exports = {warningOf, bookWarningOf, partsWarningOf, shorten, MAX_CELLS};
