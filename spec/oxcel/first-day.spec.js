// Workbooks whose first day is in 1904, as those of Excel for Mac had it: `date1904`
const {PassThrough, Readable} = require('stream');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const DAY = new Date(Date.UTC(2026, 0, 31));
const NOON = new Date(Date.UTC(2026, 1, 1, 12));
const [FIRST_1900, FIRST_1904] = [46053, 46053 - 1462];
const LINK = 'https://example.com/';
const numFmt = 'yyyy-mm-dd';
const RULE = {type: 'date', operator: 'greaterThan', allowBlank: true, formulae: [DAY]};

const fill = sheet => {
  sheet.getCell('A1').value = DAY;
  sheet.getCell('B1').value = {text: DAY, hyperlink: LINK};
  sheet.getCell('C1').value = {formula: 'A1+1.5', result: NOON};
  ['A1', 'B1', 'C1'].forEach(address => (sheet.getCell(address).numFmt = numFmt));
  sheet.getCell('D1').dataValidation = RULE;
};

const written = async (options, change = () => {}) => {
  const chunks = [];
  const stream = new PassThrough();
  stream.on('data', chunk => chunks.push(chunk));
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useStyles: true, created: DAY, ...options});
  const sheet = wb.addWorksheet('S');
  change(wb, sheet);
  fill(sheet);
  await wb.commit();
  return Buffer.concat(chunks);
};

const partsOf = async buffer => {
  const zip = await JSZip.loadAsync(buffer);
  const names = Object.keys(zip.files).filter(name => !zip.files[name].dir);
  return Object.fromEntries(await Promise.all(names.map(async name => [name, await zip.file(name).async('string')])));
};
const load = async buffer => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  return wb;
};
const valuesOf = sheet => ['A1', 'B1', 'C1'].map(address => sheet.getCell(address).value);
const VALUES = [DAY, {text: DAY, hyperlink: LINK}, {formula: 'A1+1.5', result: NOON}];

describe('workbooks whose first day is in 1904', () => {
  [false, true].forEach(useSharedStrings => {
    it(`are for who asks the streaming writer for them, ${useSharedStrings ? 'with' : 'without'} shared strings`, async () => {
      const buffer = await written({date1904: true, useSharedStrings});
      const parts = await partsOf(buffer);
      const sheet = parts['xl/worksheets/sheet1.xml'];
      expect(parts['xl/workbook.xml']).to.match(/<workbookPr [^>]*date1904="1"/);
      expect(sheet).to.match(new RegExp(`<c r="A1"[^>]*><v>${FIRST_1904}</v>`));
      expect(sheet).to.match(new RegExp(`<c r="B1"[^>]*><v>${FIRST_1904}</v>`));
      expect(sheet).to.match(new RegExp(`<c r="C1"[^>]*><f>A1\\+1.5</f><v>${FIRST_1904 + 1.5}</v>`));
      expect(sheet).to.include(`<formula1>${FIRST_1904}</formula1>`);

      const wb = await load(buffer);
      expect(wb.properties.date1904).to.equal(true);
      expect(valuesOf(wb.getWorksheet('S'))).to.deep.equal(VALUES);
      expect(wb.getWorksheet('S').getCell('D1').dataValidation.formulae).to.deep.equal([DAY]);

      const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {styles: 'cache', sharedStrings: 'cache', worksheets: 'emit'});
      const values = [];
      for await (const worksheet of reader) {
        for await (const row of worksheet) values.push(row.getCell(1).value, row.getCell(2).value, row.getCell(3).value);
      }
      expect(values).to.deep.equal([DAY, DAY, {formula: 'A1+1.5', result: FIRST_1904 + 1.5}]);
    });
  });

  it('are not what the streaming writer makes if nobody asks', async () => {
    const parts = await partsOf(await written({}));
    expect(parts['xl/workbook.xml']).to.not.include('date1904');
    expect(parts['xl/worksheets/sheet1.xml'].split(`<v>${FIRST_1900}</v>`).length).to.equal(3);
    expect(parts['xl/worksheets/sheet1.xml']).to.include(`<formula1>${FIRST_1900}</formula1>`);
    expect(await partsOf(await written({date1904: false}))).to.deep.equal(parts);
  });

  it('have the same days in the charts of the streaming writer', async () => {
    const buffer = await written({date1904: true}, (wb, sheet) => {
      sheet.addChart({type: 'line', series: [{values: 'A1:A1'}]}, 'F2:M20');
    });
    const chart = (await partsOf(buffer))['xl/charts/chart1.xml'];
    expect(chart).to.include('<c:date1904 val="1"/>');
    expect(chart).to.include(`<c:v>${FIRST_1904}</c:v>`);
  });

  it('have the day of a data validation as Excel shows it', async () => {
    const wb = new ExcelJS.Workbook();
    wb.properties.date1904 = true;
    fill(wb.addWorksheet('S'));
    const buffer = await wb.xlsx.writeBuffer();
    expect((await partsOf(buffer))['xl/worksheets/sheet1.xml']).to.include(`<formula1>${FIRST_1904}</formula1>`);
    const next = await load(buffer);
    expect(next.getWorksheet('S').getCell('D1').dataValidation.formulae).to.deep.equal([DAY]);
    expect((await partsOf(await next.xlsx.writeBuffer()))['xl/worksheets/sheet1.xml']).to.include(`<formula1>${FIRST_1904}</formula1>`);
  });
});
