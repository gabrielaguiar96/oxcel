// The what-if data tables of an .xls. The files were made with oxcel, and LibreOffice made the .xls. It
// does not write their results, so those are here as the records that Excel writes (MS-XLS 2.4.319)
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');
const {u8, u16, u32, cat, record, number, formula} = X;

const read = name => fs.readFileSync(path.join(__dirname, 'data/xls', name));
const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const open = async (bytes, options) => {
  const workbook = await load(bytes, options);
  const saved = await workbook.xlsx.writeBuffer();
  const zip = await JSZip.loadAsync(saved);
  return {
    sheet: workbook.worksheets[0],
    saved: (await load(saved)).worksheets[0],
    xml: await zip.file('xl/worksheets/sheet1.xml').async('string'),
    warnings: workbook.warnings.map(({feature, count}) => [feature, count]),
  };
};
const tablesOf = xml => xml.match(/<f t="dataTable"[^>]*>/g) || [];

// the first and last row, the first and last column, some flags, and the places of the two inputs
const [ALWAYS, ROW, BOTH, GONE_1, GONE_2] = [1, 4, 8, 16, 32];
const table = ([top, bottom, left, right], flags, ...inputs) =>
  record(0x236, u16(top, bottom), u8(left, right), u16(flags), u16(...inputs));
// the result of a table that starts there
const result = (row, col, value, [top, left] = [1, 1]) => formula(row, col, cat(u8(2), u16(top, left)), {result: value});
const GARBAGE = [0x4084, 0];
const CELLS = [number(0, 0, 7), result(1, 2, 11), result(2, 1, 12), result(2, 2, 13)];

(engine && engine.readXls ? describe : describe.skip)('oxcel: the what-if data tables of an .xls', () => {
  it('of a file of LibreOffice', async () => {
    const [now, before] = await Promise.all(['data-tables.xls', 'data-tables.xlsx'].map(name => open(read(name))));
    expect(now.warnings).to.deep.equal([]);
    ['B5', 'E5', 'B11'].forEach(address => {
      const [mine, theirs] = [now.sheet, before.sheet].map(sheet => sheet.getCell(address).value);
      expect(mine.shareType).to.equal('dataTable');
      expect(mine.ref).to.equal(theirs.ref);
      expect(mine.dataTable).to.deep.equal({...theirs.dataTable, ca: '1'});
      expect(now.saved.getCell(address).value).to.deep.equal(mine);
    });
    expect(now.sheet.getCell('B4').value).to.deep.equal({formula: 'C2*D3', result: 6});
  });

  it('each kind, with its results', async () => {
    const kinds = [
      [0, [4, 0, ...GARBAGE], {r1: 'A5'}],
      [ROW, [4, 0, 0xffff, 0], {dtr: '1', r1: 'A5'}],
      [BOTH | ROW | ALWAYS, [4, 0, 5, 3], {dt2D: '1', dtr: '1', r1: 'A5', r2: 'D6', ca: '1'}],
      [BOTH, [4, 0, 5, 3], {dt2D: '1', dtr: '1', r1: 'A5', r2: 'D6'}],
      [GONE_1 | GONE_2, [0xffff, 0xffff, ...GARBAGE], {del1: '1'}],
      [BOTH | GONE_2, [4, 255, 0xffff, 0xffff], {dt2D: '1', dtr: '1', del2: '1', r1: 'IV5'}],
    ];
    for (const [flags, inputs, dataTable] of kinds) {
      const {sheet, saved, xml, warnings} = await open(X.file([result(1, 1, 10), table([1, 2, 1, 2], flags, ...inputs), ...CELLS]));
      expect(warnings).to.deep.equal([]);
      [sheet, saved].forEach(one => {
        expect(one.getCell('B2').value).to.deep.equal({shareType: 'dataTable', ref: 'B2:C3', result: 10, dataTable});
        expect(['A1', 'C2', 'B3', 'C3'].map(address => one.getCell(address).value)).to.deep.equal([7, 11, 12, 13]);
      });
      expect(tablesOf(xml)).to.have.length(1);
    }
  });

  it('as LibreOffice writes them, with the rows in four bytes', async () => {
    const wide = (flags, ...data) => record(0x236, u16(1, 2), u8(1, 2), u16(flags), ...data);
    const NOTHING = u32(0);
    const kinds = [
      [[0, u32(4), u16(1), NOTHING], {r1: 'B5'}],
      [[ROW, u32(4), u16(1), NOTHING], {dtr: '1', r1: 'B5'}],
      [[BOTH, u32(4), u16(1), u32(6), u16(3)], {dt2D: '1', dtr: '1', r1: 'B5', r2: 'D7'}],
      [[0, u32(65536), u16(1), NOTHING]],
      [[BOTH, u32(4), u16(1), u32(65536), u16(3)]],
      // neither of the two
      [[0, u32(4), u16(1), u32(6), u16(3)]],
      [[BOTH, u32(4), u16(1), NOTHING]],
    ];
    for (const [data, dataTable] of kinds) {
      const {sheet, warnings} = await open(X.file([result(1, 1, 10), wide(...data), ...CELLS]));
      expect(warnings).to.deep.equal(dataTable ? [] : [['dataTables', 1]]);
      expect(sheet.getCell('B2').value).to.deep.equal(dataTable ? {shareType: 'dataTable', ref: 'B2:C3', result: 10, dataTable} : 10);
    }
  });

  it('with one cell, with a text and with an error', async () => {
    const TEXT = u8(0, 0, 0, 0, 0, 0, 255, 255);
    const ERROR = u8(2, 0, 7, 0, 0, 0, 255, 255);
    const {sheet, xml, warnings} = await open(
      X.file([
        result(1, 1, TEXT),
        table([1, 1, 1, 1], 0, 4, 0, 0, 0),
        record(0x207, X.text16('a & b')),
        result(1, 3, ERROR, [1, 3]),
        table([1, 1, 3, 3], 0, 4, 0, 0, 0),
      ])
    );
    expect(warnings).to.deep.equal([]);
    expect(sheet.getCell('B2').value).to.deep.equal({shareType: 'dataTable', ref: 'B2', result: 'a & b', dataTable: {r1: 'A5'}});
    expect(sheet.getCell('D2').value).to.deep.include({ref: 'D2', result: {error: '#DIV/0!'}});
    expect(tablesOf(xml)).to.have.length(2);
  });

  it('can change and move with its cells', async () => {
    const workbook = await load(X.file([result(1, 1, 10), table([1, 2, 1, 2], 0, 4, 0, 0, 0), ...CELLS]));
    const [sheet] = workbook.worksheets;
    workbook.moveFormulas = true;
    sheet.spliceRows(1, 0, []);
    const [saved] = (await load(await workbook.xlsx.writeBuffer())).worksheets;
    expect(saved.getCell('B3').value).to.deep.equal({shareType: 'dataTable', ref: 'B3:C4', result: 10, dataTable: {r1: 'A6'}});
  });

  it('nobody has to read them', async () => {
    const {sheet} = await open(X.file([result(1, 1, 10), table([1, 2, 1, 2], 0, 4, 0, 0, 0)]), {ignoreNodes: ['sheetData']});
    expect(sheet.getCell('B2').value).to.equal(null);
  });

  it('one that is damaged gives a warning, and the results are there', async () => {
    const good = table([1, 2, 1, 2], 0, 4, 0, 0, 0);
    const wrong = [
      [result(1, 1, 10), record(0x236, good.subarray(4, 17))],
      [result(1, 1, 10), table([2, 1, 1, 2], 0, 4, 0, 0, 0)],
      [result(1, 1, 10), table([1, 2, 1, 2], 0, 4, 256, 0, 0)],
      // another cell, one that is not there, and one without the formula
      [result(1, 1, 10), table([1, 2, 0, 2], 0, 4, 0, 0, 0)],
      [result(1, 1, 10), table([9, 9, 9, 9], 0, 4, 0, 0, 0)],
      [number(1, 1, 10), good],
    ];
    for (const records of wrong) {
      const {sheet, xml, warnings} = await open(X.file([...records, ...CELLS]));
      expect(warnings).to.deep.equal([['dataTables', 1]]);
      expect(sheet.getCell('B2').value).to.equal(10);
      expect(sheet.getCell('C3').value).to.equal(13);
      expect(tablesOf(xml)).to.deep.equal([]);
    }
    const twice = await open(X.file([result(1, 1, 10), good, good, ...CELLS]));
    expect(twice.warnings).to.deep.equal([['dataTables', 1]]);
    expect(tablesOf(twice.xml)).to.have.length(1);
  });
});
