// Files with many of one thing, for bench/speed.js. A step that looks at all the others for each one
// shows here, and not in a file with only cells
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64'
);
const size = {width: 9, height: 9};

const times = (count, work) => {
  for (let i = 1; i <= count; i++) work(i);
};
const column = (sheet, count) => times(count, i => sheet.addRow([i]));

module.exports = {
  links: (book, sheet) => times(5000, i => sheet.addRow([{text: `link ${i}`, hyperlink: `https://example.com/${i}`}])),
  innerLinks: (book, sheet) => times(5000, i => sheet.addRow([{text: `link ${i}`, hyperlink: `#Data!A${i}`}])),
  notes: (book, sheet) => {
    column(sheet, 2000);
    times(2000, i => (sheet.getCell(i, 1).note = `note ${i}`));
  },
  rules: (book, sheet) => {
    column(sheet, 2000);
    times(2000, i =>
      sheet.addConditionalFormatting({
        ref: `A${i}`,
        rules: [{type: 'expression', formulae: [`A${i}>5`], style: {font: {bold: true}}}],
      })
    );
  },
  validations: (book, sheet) => {
    column(sheet, 3000);
    times(3000, i => (sheet.getCell(i, 1).dataValidation = {type: 'whole', operator: 'greaterThan', formulae: [i]}));
  },
  merges: (book, sheet) => {
    times(3000, i => sheet.addRow([i, i]));
    times(3000, i => sheet.mergeCells(i, 1, i, 2));
  },
  names: (book, sheet) => {
    column(sheet, 2000);
    times(2000, i => book.definedNames.add(`Data!$A$${i}`, `name_${i}`));
  },
  // half of them are the same image
  images: (book, sheet) => {
    const same = book.addImage({buffer: PNG, extension: 'png'});
    times(600, i => {
      const other = () => book.addImage({buffer: Buffer.concat([PNG, Buffer.from(`${i}`)]), extension: 'png'});
      sheet.addImage(i % 2 ? same : other(), {tl: {col: 0, row: i}, ext: size});
    });
  },
  sheets: book => times(200, i => book.addWorksheet(`Sheet ${i}`).addRow([i, {formula: 'Data!A1', result: 1}])),
  tables: (book, sheet) =>
    times(200, i =>
      sheet.addTable({
        name: `Table_${i}`,
        ref: `A${i * 4}`,
        headerRow: true,
        columns: [{name: 'a'}, {name: 'b'}],
        rows: [[1, 2], [3, 4]],
      })
    ),
  styles: (book, sheet) =>
    times(3000, i => {
      const cell = sheet.getCell(i, 1);
      cell.value = i;
      cell.font = {size: 8 + i / 100, name: 'Arial'};
      cell.numFmt = `0.0"${i}"`;
    }),
  richTexts: (book, sheet) =>
    times(4000, i => sheet.addRow([{richText: [{text: `text ${i}`}, {font: {bold: true}, text: 'bold'}]}])),
  // Excel has codes like this one in a text for what XML can not have
  codedTexts: (book, sheet) =>
    times(12000, i => sheet.addRow(['a', 'b', 'c', 'd'].map(letter => `${letter}${i}_x000D_\nother line`))),
  formulas: (book, sheet) => times(8000, i => sheet.addRow([i, {formula: `A${i}*2`, result: i * 2}])),
  sharedFormulas: (book, sheet) => {
    column(sheet, 8000);
    sheet.fillFormula('B1:B8000', 'A1*2', i => i * 2);
  },
  rowFormats: (book, sheet) =>
    times(8000, i => {
      const row = sheet.getRow(i);
      row.getCell(1).value = i;
      row.height = 20 + (i % 5);
      row.outlineLevel = i % 3;
    }),
  pageBreaks: (book, sheet) => {
    column(sheet, 1000);
    times(1000, i => sheet.getRow(i).addPageBreak());
  },
};
