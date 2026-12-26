// What a cell says about its value.
const {load} = require('./edit-xml');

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

  it('the text is a text for links with rich text and for merged cells', async () => {
    const richText = [{text: 'a '}, {font: {bold: true}, text: 'b'}];
    const worksheet = sheet([[{text: {richText}, hyperlink: 'http://a.b'}, {text: 'x', hyperlink: 'http://a.b'}], [null], [{richText}], [0]]);
    ['A2:B2', 'A3:B3', 'A4:B4', 'C1:D1'].forEach(range => worksheet.mergeCells(range));
    const again = (await load(await worksheet.workbook.xlsx.writeBuffer())).getWorksheet('S');
    [worksheet, again].forEach(ws => {
      expect(['A1', 'B1', 'B2', 'B3', 'B4', 'D1'].map(address => ws.getCell(address).text)).to.deep.equal(['a b', 'x', '', 'a b', '0', '']);
      expect(ws.getCell('A1').html).to.equal('a b');
      expect(ws.getCell('A1').value.text).to.deep.equal({richText});
    });
  });

  it('writes the results that are 0 or false to a CSV', async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    worksheet.getCell('A1').value = {formula: '1-1', result: 0};
    worksheet.getCell('B1').value = {formula: '1>2', result: false};
    worksheet.getCell('C1').value = {formula: 'X1'};
    worksheet.getCell('D1').value = {formula: '1-1', shareType: 'shared', ref: 'D1:E1', result: 0};
    worksheet.getCell('E1').value = {sharedFormula: 'D1', result: 0};
    expect((await workbook.csv.writeBuffer()).toString()).to.equal('0,false,,0,0');
  });

  it('keep what the model of another says, and do not share it', async () => {
    const workbook = new ExcelJS.Workbook();
    const source = workbook.addWorksheet('S');
    const date = new Date(Date.UTC(2020, 1, 3));
    const values = ['text', '', 5, 0, true, false, date, {richText: [{text: 'rich'}]}, {error: '#N/A'}, {text: 'x', hyperlink: 'http://a.b'}, {formula: 'A9', result: 7}, {formula: 'A9'}];
    source.addRow(values);
    source.getCell('A1').font = {bold: true};
    source.getCell('C1').note = 'note';
    const copy = workbook.addWorksheet('copy');
    copy.model = {...source.model, name: 'copy'};
    const look = worksheet => worksheet.getRow(1).values.slice(1);
    expect(look(copy)).to.deep.equal(values);
    expect(copy.getCell('A1').font).to.deep.equal({bold: true});
    expect(copy.getCell('C1').note).to.equal('note');
    expect(copy.model.rows).to.deep.equal(source.model.rows);
    source.insertRow(1, ['new']);
    source.getCell('A2').value = 'other';
    expect(look(copy)).to.deep.equal(values);
    expect(copy.model.rows[0].cells.map(({address}) => address)).to.deep.equal([...'ABCDEFGHIJKL'].map(letter => `${letter}1`));
    const again = await load(await workbook.xlsx.writeBuffer());
    expect(again.getWorksheet('copy').getCell('A1').value).to.equal('text');
    expect(again.getWorksheet('copy').getCell('G1').value).to.deep.equal(date);
  });

  it('have the model that the user gives, as in ExcelJS', () => {
    const {ValueType: Types} = ExcelJS;
    const cell = sheet().getCell('B2');
    const models = [
      {address: 'B2', type: Types.Number, value: 5, style: {}},
      {address: 'C7', type: Types.Number, value: 5, style: {}},
      {type: Types.String, value: 'x', style: {}},
      {address: 'B2', type: Types.String, value: 5, style: {}},
      {address: 'B2', type: Types.Number, value: 5, style: {}, extra: 1},
    ];
    models.forEach(model => {
      cell.value = {formula: 'A1'};
      cell.model = model;
      expect(cell.model).to.deep.equal(model);
      expect(cell.value).to.equal(model.value);
      expect(cell.address).to.equal('B2');
    });
  });
});
