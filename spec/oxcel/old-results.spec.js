// With `moveFormulas` a formula can have other cells and its old result. The file says that Excel must calculate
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

describe('The results of formulas that moved', () => {
  it('are old, and the file asks for new ones', async () => {
    const workbook = make(insert);
    const cell = workbook.getWorksheet('S').getCell('C1');
    expect(cell.value).to.deep.equal({formula: 'SUM(A1:A3)', result: 300});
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
