// With `moveFormulas` a formula that has other cells now loses its old result, and the file says that Excel must calculate
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const bookOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  return zip.files['xl/workbook.xml'].async('string');
};
const calcOf = async workbook => /<calcPr[^>]*>/.exec(await bookOf(workbook))[0];
const isOn = async workbook => /fullCalcOnLoad="1"/.test(await calcOf(workbook));

const make = (change, moveFormulas = true) => {
  const workbook = new ExcelJS.Workbook();
  workbook.moveFormulas = moveFormulas;
  const sheet = workbook.addWorksheet('S');
  [100, 200].forEach(value => sheet.addRow([value]));
  sheet.getCell('C1').value = {formula: 'SUM(A1:A2)', result: 300};
  if (change) change(sheet, workbook);
  return workbook;
};
const insert = sheet => sheet.insertRow(2, [50]);

// {formula: result} of the other sheet after a change
const resultsAfter = change => {
  const workbook = new ExcelJS.Workbook();
  workbook.moveFormulas = true;
  const [sheet, other] = ['S', 'O'].map(name => workbook.addWorksheet(name));
  for (let row = 1; row <= 9; row++) sheet.addRow([row, row, row]);
  const columns = [{name: 'a'}, {name: 'b'}];
  sheet.addTable({name: 'Sales', ref: 'E2', headerRow: true, columns, rows: [[1, 2], [3, 4], [5, 6]]});
  workbook.definedNames.add('S!$A$2:$A$5', 'Few');
  workbook.definedNames.add('S!$A$8', 'One');
  workbook.definedNames.model = [...workbook.definedNames.model, {name: 'Way', ranges: [], formula: 'OFFSET(S!$A$1:$A$9,0,0)'}];
  const formulas = [
    'SUM(S!A1:A9)', 'SUM(S!A:A)', 'SUM(S!A1:C1)', 'S!A9*2', 'SUM(few)+1', 'SUM(Way)', 'One', 'SUM(Sales[b])', 'ROWS(Sales)',
    'Sales[[#This Row],[b]]*2', 'Few2&"Few"', 'Few(1)', 'O!A1',
  ];
  formulas.forEach((formula, i) => (other.getCell(i + 1, 1).value = {formula, result: 1}));
  change(sheet);
  return formulas.filter((_formula, i) => other.getCell(i + 1, 1).result === undefined);
};

describe('The results of formulas that moved', () => {
  it('go away only if the formula has other cells, also by a name or a table', () => {
    const all = ['SUM(S!A1:A9)', 'SUM(S!A:A)', 'SUM(few)+1', 'SUM(Way)', 'SUM(Sales[b])', 'ROWS(Sales)'];
    expect(resultsAfter(sheet => sheet.insertRow(4, [1]))).to.deep.equal(all);
    expect(resultsAfter(sheet => sheet.spliceRows(4, 1))).to.deep.equal(all);
    expect(resultsAfter(sheet => sheet.insertRow(1, [1]))).to.deep.equal(['SUM(S!A:A)']);
    expect(resultsAfter(sheet => sheet.insertRow(6, [1]))).to.deep.equal(['SUM(S!A1:A9)', 'SUM(S!A:A)', 'SUM(Way)']);
    expect(resultsAfter(sheet => sheet.spliceColumns(2, 0, [1]))).to.deep.equal(['SUM(S!A1:C1)']);
    expect(resultsAfter(sheet => sheet.spliceRows(4, 1, [1]))).to.deep.equal([]);
  });

  it('go away for all the cells of a shared formula', () => {
    const workbook = make();
    const sheet = workbook.getWorksheet('S');
    sheet.fillFormula('E1:G1', 'SUM(A$1:A$2)', () => 1);
    sheet.insertRow(2, [50]);
    ['E1', 'F1', 'G1'].forEach((address, i) => {
      expect(sheet.getCell(address).formula).to.equal(`SUM(${'ABC'[i]}$1:${'ABC'[i]}$3)`);
      expect(sheet.getCell(address).result).to.equal(undefined);
    });
  });

  it('do not change a file that nobody changed', async () => {
    for (const value of ['0', '1']) {
      const zip = await JSZip.loadAsync(await make().xlsx.writeBuffer());
      const text = await zip.files['xl/workbook.xml'].async('string');
      const calc = `<calcPr calcId="171027" fullCalcOnLoad="${value}"/>`;
      zip.file('xl/workbook.xml', text.replace(/<calcPr[^>]*>/, calc));
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
      expect(workbook.calcProperties).to.deep.equal({});
      expect(await calcOf(workbook)).to.equal(calc);
      // the formulas do not move without the option
      workbook.getWorksheet('S').insertRow(2, [50]);
      expect(await calcOf(workbook)).to.equal(calc);
      expect(workbook.getWorksheet('S').getCell('C1').value).to.deep.equal({formula: 'SUM(A1:A2)', result: 300});
    }
  });

  it('go away, and the file asks for new ones', async () => {
    const workbook = make(insert);
    const cell = workbook.getWorksheet('S').getCell('C1');
    expect(cell.value).to.deep.equal({formula: 'SUM(A1:A3)'});
    expect(await isOn(workbook)).to.equal(true);
    // the user does not see it
    expect(workbook.calcProperties).to.deep.equal({});
    const again = new ExcelJS.Workbook();
    await again.xlsx.load(await workbook.xlsx.writeBuffer());
    expect(again.calcProperties).to.deep.equal({});
    // a copy has the old results too
    const copy = new ExcelJS.Workbook();
    copy.model = workbook.model;
    expect(await isOn(copy)).to.equal(true);
  });

  it('do not change what the user says', async () => {
    const workbook = make(insert);
    workbook.calcProperties.fullCalcOnLoad = false;
    expect(await isOn(workbook)).to.equal(false);
    expect(workbook.calcProperties).to.deep.equal({fullCalcOnLoad: false});
    // also if the file says something else
    const again = new ExcelJS.Workbook();
    await again.xlsx.load(await make(insert).xlsx.writeBuffer());
    expect(await isOn(again)).to.equal(true);
    again.calcProperties.fullCalcOnLoad = false;
    expect(await isOn(again)).to.equal(false);
    workbook.calcProperties = {fullCalcOnLoad: true};
    expect(await isOn(workbook)).to.equal(true);
  });

  it('are asked for only if rows or columns moved under formulas', async () => {
    const plain = '<calcPr calcId="171027"/>';
    expect(await calcOf(make())).to.equal(plain);
    expect(await calcOf(make(insert, false))).to.equal(plain);
    // other values in the same rows
    expect(await calcOf(make(sheet => sheet.spliceRows(2, 1, [5])))).to.equal(plain);
    const none = new ExcelJS.Workbook();
    none.moveFormulas = true;
    none.addWorksheet('S').addRow([1]);
    none.getWorksheet('S').insertRow(1, [2]);
    expect(await calcOf(none)).to.equal(plain);
    const other = make((_sheet, workbook) => workbook.addWorksheet('T').insertRow(1, [1]));
    other.getWorksheet('S').spliceColumns(2, 1);
    expect(await isOn(other)).to.equal(true);
  });
});
