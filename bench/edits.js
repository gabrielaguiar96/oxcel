// Changes to a sheet that was read, for bench/speed.js. make writes the file, and only edit is measured
const times = (count, work) => {
  for (let i = 1; i <= count; i++) work(i);
};

// rows with values and a style, a merge in some of them, and a name for some of them
const make = (book, sheet) => {
  times(3000, i => {
    const row = sheet.addRow([i, `text ${i}`, i / 7, new Date(1.7e12 + i * 864e5)]);
    row.getCell(3).numFmt = '0.00';
    if (i % 10 === 0) sheet.mergeCells(i, 5, i, 7);
    if (i % 100 === 0) book.definedNames.add(`Data!$A$${i}`, `row_${i}`);
  });
};

module.exports = {
  insertRow: {make, edit: (book, sheet) => times(40, i => sheet.insertRow(i * 20, [i, 'new']))},
  spliceRows: {make, edit: (book, sheet) => times(40, i => sheet.spliceRows(i * 20, 2, [i, 'new']))},
  // by its address, as most people do
  getCell: {
    make,
    edit: (book, sheet) =>
      times(20, lap =>
        times(3000, i => {
          sheet.getCell(`A${i}`).value = i + lap;
        })
      ),
  },
  mergeCells: {make, edit: (book, sheet) => times(3000, i => sheet.mergeCells(`I${i}:J${i}`))},
  // the usual way to copy a sheet
  copySheet: {
    make,
    edit: (book, sheet) =>
      times(3, i => {
        const other = book.addWorksheet(`Copy ${i}`);
        other.model = {...sheet.model, name: other.name};
      }),
  },
  manyNames: {
    make: (book, sheet) =>
      times(3200, i => {
        sheet.addRow([i]);
        book.definedNames.add(`Data!$A$${i}`, `name_${i}`);
      }),
    edit: (book, sheet) => times(3, i => sheet.insertRow(i * 20, [i])),
  },
};
