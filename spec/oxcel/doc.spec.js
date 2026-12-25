// The compact rows must behave like the rows of the original ExcelJS.
const Original = require('exceljs-original');
const {operations, apply} = require('./random-sheet');

const ExcelJS = verquire('exceljs');

describe('compact rows', () => {
  it('give the same sheet as the original after random operations', function() {
    this.timeout(60000);
    for (let seed = 1; seed <= 150; seed++) {
      const list = operations(seed, 25);
      const expected = apply(Original, list, true).steps;
      const actual = apply(ExcelJS, operations(seed, 25), true).steps;
      expected.forEach((step, i) => {
        expect(actual[i], `seed ${seed}, step ${i}`).to.deep.equal(step);
      });
    }
  });

  it('keep the value of the time of the call when the user changes the object later', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    const value = {formula: 'A1', result: 1};
    ws.addRow([value]);
    value.formula = 'B1';
    ws.addRow([value]);
    expect(ws.getCell('A1').formula).to.equal('A1');
    expect(ws.getCell('A2').formula).to.equal('B1');
  });

  it('change the style of one cell only through cell.style', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    ws.columns = [{style: {numFmt: '0.00'}}];
    ws.addRow([1]);
    ws.addRow([2]);
    ws.getCell('A1').style.font = {bold: true};
    expect(ws.getCell('A1').style).to.deep.equal({numFmt: '0.00', font: {bold: true}});
    expect(ws.getCell('A2').style).to.deep.equal({numFmt: '0.00'});
    ws.addRow([3]);
    expect(ws.getCell('A3').style).to.deep.equal({numFmt: '0.00'});
    expect(ws.getColumn(1).style).to.deep.equal({numFmt: '0.00'});
  });

  it('share the style of merged cells', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    ws.addRow(['title']);
    ws.mergeCells('A1:C1');
    ws.getCell('A1').border = {top: {style: 'thin'}};
    expect(ws.getCell('C1').border).to.deep.equal({top: {style: 'thin'}});
  });

  it('do not make cells for plain values', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    const row = ws.addRow([1, 'a', true, new Date(), null]);
    row.font = {bold: true};
    expect(row.values.length).to.equal(5);
    expect(row._slots.some(slot => slot instanceof Object && !(slot instanceof Date))).to.equal(false);
  });
});
