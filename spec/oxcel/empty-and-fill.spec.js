// A common use: read a file made before, take its rows away and fill it again. Nothing comes in the place
// of the rows, so all that is around the cells stays, as in ExcelJS
const {load, partOf, SHEET} = require('./edit-xml');
const {TABLE, xmlOf} = require('./patch');

const ExcelJS = verquire('exceljs');

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const TOTALS = 'SUBTOTAL(109,Sales[b])';

const template = async (options = {}) => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('S');
  const other = workbook.addWorksheet('Other');
  worksheet.addTable({
    name: 'Sales',
    ref: 'A1',
    columns: [{name: 'a'}, {name: 'b', totalsRowFunction: 'sum'}],
    rows: Array.from({length: options.totalsRow ? 8 : 9}, (_, i) => [i, i * 2]),
    ...options,
  });
  for (let row = 2; row <= 10; row++) {
    worksheet.getCell(row, 2).dataValidation = {type: 'whole', operator: 'greaterThan', formulae: ['A2+$C$5']};
  }
  worksheet.addConditionalFormatting({
    ref: 'A2:A10',
    rules: [{type: 'expression', formulae: ['A2>$C$5'], style: {font: {bold: true}}}],
  });
  worksheet.autoFilter = 'D1:E10';
  worksheet.pageSetup.printArea = 'A1:B10';
  worksheet.pageSetup.printTitlesRow = '1:1';
  worksheet.getRow(5).addPageBreak();
  worksheet.addImage(workbook.addImage({base64: PNG, extension: 'png'}), {
    tl: {col: 3, row: 4},
    br: {col: 4, row: 8},
    editAs: 'twoCell',
  });
  workbook.definedNames.add('S!$A$2:$A$10', 'data');
  other.getCell('A1').dataValidation = {type: 'list', formulae: ['S!$A$2:$A$10']};
  other.getCell('A2').value = {formula: 'SUM(S!A2:A10)', result: 36};
  other.addConditionalFormatting({ref: 'A1:A9', rules: [{type: 'expression', formulae: ['S!$A$5>1'], style: {}}]});
  return load(await workbook.xlsx.writeBuffer());
};

const around = workbook => {
  const [worksheet, other] = ['S', 'Other'].map(name => workbook.getWorksheet(name));
  return {
    table: worksheet.getTables().map(({table}) => [table.tableRef, table.columns.map(({name}) => name), table.totalsRow]),
    formats: [worksheet, other].map(sheet => sheet.conditionalFormattings.map(({ref, rules}) => [ref, rules[0].formulae])),
    validations: [2, 6, 10].map(row => (worksheet.dataValidations.find(`B${row}`) || {}).formulae),
    list: other.getCell('A1').dataValidation.formulae,
    filter: worksheet.autoFilter,
    print: [worksheet.pageSetup.printArea, worksheet.pageSetup.printTitlesRow],
    breaks: worksheet.rowBreaks.map(({id}) => id),
    images: worksheet.getImages().map(({range: {tl, br}}) => [tl.nativeRow, br.nativeRow]),
  };
};

const fill = (worksheet, from) => {
  if (from === 1) worksheet.addRow(['a', 'b']);
  for (let row = Math.max(from, 2); row <= 10; row++) worksheet.addRow([row, row]);
};

describe('a sheet that is emptied and filled again', () => {
  [1, 2, 3].forEach(from => {
    it(`keeps what is around its cells: rows ${from} to the end`, async () => {
      const workbook = await template();
      const before = around(workbook);
      const worksheet = workbook.getWorksheet('S');
      worksheet.spliceRows(from, worksheet.rowCount - from + 1);
      expect(around(workbook)).to.deep.equal(before);
      fill(worksheet, from);
      const again = await load(await workbook.xlsx.writeBuffer());
      expect(around(again)).to.deep.equal(before);
      expect(before.table).to.deep.equal([['A1:B10', ['a', 'b'], false]]);
      expect(again.getWorksheet('S').getCell('A10').value).to.equal(10);
      expect(again.getWorksheet('Other').getCell('A2').formula).to.equal('SUM(S!A2:A10)');
      // the names of cells go away with them, as in ExcelJS
      const names = again.definedNames.model.map(({ranges}) => ranges);
      expect(names).to.deep.equal(from === 3 ? [['S!$A$2']] : []);
    });
  });

  it('is the same with fewer rows in the same call, for columns, and with empty rows below', async () => {
    const changes = [
      worksheet => worksheet.spliceRows(2, 9, [1, 1], [2, 2]),
      worksheet => worksheet.spliceColumns(1, 5),
      worksheet => worksheet.spliceColumns(2, 9, ['b', 7]),
      worksheet => {
        worksheet.getCell('A20').font = {bold: true};
        worksheet.spliceRows(2, 9);
      },
      worksheet => {
        for (let row = 10; row > 1; row--) worksheet.spliceRows(row, 1);
      },
    ];
    for (const change of changes) {
      // eslint-disable-next-line no-await-in-loop
      const workbook = await template();
      const before = around(workbook);
      change(workbook.getWorksheet('S'));
      expect(around(workbook), `${change}`).to.deep.equal(before);
      // eslint-disable-next-line no-await-in-loop
      expect(around(await load(await workbook.xlsx.writeBuffer())), `${change}`).to.deep.equal(before);
    }
  });

  it('follows as in Excel if a value, a note or a merge comes up', async () => {
    const contents = [
      worksheet => (worksheet.getCell('H12').value = 1),
      worksheet => (worksheet.getCell('H12').note = 'note'),
      worksheet => worksheet.mergeCells('H12:I12'),
    ];
    for (const content of contents) {
      // eslint-disable-next-line no-await-in-loop
      const workbook = await template();
      const worksheet = workbook.getWorksheet('S');
      content(worksheet);
      expect(() => worksheet.spliceRows(1, 1), `${content}`).to.throw('is the header of the table Sales');
      worksheet.spliceRows(3, 8);
      const {table, formats, validations, filter, print} = around(workbook);
      expect([table[0][0], formats[0][0][0], filter, print[0]], `${content}`).to.deep.equal([
        'A1:B2',
        'A2:A2',
        'D1:E2',
        'A1:B2',
      ]);
      expect(validations[1]).to.equal(undefined);
    }
  });

  it('has a table that Excel opens: the header and the totals are there', async () => {
    const workbook = await template({totalsRow: true});
    const worksheet = workbook.getWorksheet('S');
    worksheet.spliceRows(1, 10);
    // the names are in the file, and not before
    expect(worksheet.getCell('A1').value).to.equal(null);
    const again = (await load(await workbook.xlsx.writeBuffer())).getWorksheet('S');
    expect(again.getRow(1).values).to.deep.equal([, 'a', 'b']);
    expect(again.getRow(10).values).to.deep.equal([, 'Total', {formula: TOTALS}]);
    expect(around(again.workbook).table).to.deep.equal([['A1:B10', ['a', 'b'], true]]);
  });

  it('gives the columns of the table the names that the new header has', async () => {
    const workbook = await template({totalsRow: true});
    const worksheet = workbook.getWorksheet('S');
    worksheet.spliceRows(1, 10);
    worksheet.addRow([2026, 'A name']);
    for (let i = 0; i < 9; i++) worksheet.addRow([`x${i}`, i]);
    // a copy of the sheet knows it too
    const copy = workbook.addWorksheet('Copy');
    copy.model = {...worksheet.model, name: 'Copy', id: copy.id};
    const xml = await xmlOf(workbook, TABLE);
    expect(xml).to.contain('name="2026" totalsRowLabel="x8"');
    expect(xml).to.contain('name="A name"');
    expect(xml).not.to.contain('totalsRowFunction');
    expect(await partOf(workbook, SHEET)).to.contain('<c r="A1" t="s">');
    const again = await load(await workbook.xlsx.writeBuffer());
    ['S', 'Copy'].forEach(name => {
      expect(again.getWorksheet(name).getRow(1).values, name).to.deep.equal([, '2026', 'A name']);
      expect(again.getWorksheet(name).getTables()[0].table.columns.map(column => column.name)).to.deep.equal(['2026', 'A name']);
    });
  });

  it('works for a table of addTable, that still takes changes', async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    const table = worksheet.addTable({name: 'Sales', ref: 'A1', columns: [{name: 'a'}, {name: 'b'}], rows: [[1, 2], [3, 4]]});
    worksheet.spliceRows(1, 3);
    worksheet.addRow(['c', 'd']);
    worksheet.addRow([5, 6]);
    expect(await xmlOf(workbook, TABLE)).to.contain('name="c"');
    expect(table.table.tableRef).to.equal('A1:B3');
    expect(table.getColumn(1).name).to.equal('d');
  });

  it('changes only the formulas with workbook.moveFormulas', async () => {
    const workbook = await template();
    workbook.moveFormulas = true;
    const before = around(workbook);
    const worksheet = workbook.getWorksheet('S');
    worksheet.spliceRows(4, 7);
    fill(worksheet, 4);
    const now = around(workbook);
    // what has no $ is about the cells of the rule, and they stay
    expect(now).to.deep.equal({
      ...before,
      formats: [[['A2:A10', ['A2>#REF!']]], [['A1:A9', ['S!#REF!>1']]]],
      validations: Array(3).fill(['A2+#REF!']),
      list: ['S!$A$2:$A$3'],
    });
    expect(workbook.getWorksheet('Other').getCell('A2').value).to.deep.equal({formula: 'SUM(S!A2:A3)'});
  });
});
