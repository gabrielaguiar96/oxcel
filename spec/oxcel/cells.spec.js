// What a cell says about its value.
const {load} = require('./patch');

const ExcelJS = verquire('exceljs');

const sheet = (rows = []) => {
  const worksheet = new ExcelJS.Workbook().addWorksheet('S');
  worksheet.addRows(rows);
  return worksheet;
};

describe('cells', () => {
  it('a result that is 0, false or an empty text is a result', async () => {
    const results = [0, false, '', NaN, 5];
    const worksheet = sheet([results.map(result => ({formula: 'A9', result}))]);
    worksheet.fillFormula('A2:B2', 'A9', [0, 0]);
    worksheet.addRow([worksheet.getCell('A1').value, {formula: 'A9', result: null}]);
    const look = ws => [
      ws.getRow(1).values.slice(1, 4),
      ['A2', 'B2', 'A3'].map(address => ws.getCell(address).value.result),
      ws.getRow(1).values.slice(1, 4).map((_value, i) => ws.getRow(1).getCell(i + 1).text),
    ];
    const expected = [
      [{formula: 'A9', result: 0}, {formula: 'A9', result: false}, {formula: 'A9', result: ''}],
      [0, 0, 0],
      ['0', 'false', ''],
    ];
    expect(look(worksheet)).to.deep.equal(expected);
    expect(worksheet.getCell('B3').value).to.deep.equal({formula: 'A9'});
    const again = await load(await worksheet.workbook.xlsx.writeBuffer());
    expect(again.getWorksheet('S').getRow(1).values.slice(1, 3)).to.deep.equal(expected[0].slice(0, 2));
    expect(again.getWorksheet('S').getCell('B2').value.result).to.equal(0);
  });
});
