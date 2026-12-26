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

module.exports = {warningOf, bookWarningOf};
