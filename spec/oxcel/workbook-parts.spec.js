// What a workbook says about its sheets: the lock of its structure, and the names of the filters.
const {check} = require('./package');
const {load, patchFile, streamed} = require('./patch-file');

const ExcelJS = verquire('exceljs');

const BOOK = 'xl/workbook.xml';

const create = (names = ['S']) => {
  const wb = new ExcelJS.Workbook();
  names.forEach(name => {
    const ws = wb.addWorksheet(name);
    ws.addRow(['Name', 'Age']);
    ws.addRow(['John', 30]);
  });
  return wb;
};

const write = async wb => check(await wb.xlsx.writeBuffer());

describe('the protection of a workbook', () => {
  const protection =
    '<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="a+/b==" workbookSaltValue="c==" workbookSpinCount="100000" lockStructure="1"/>';

  it('is the same after load and write', async () => {
    const buffer = await patchFile(await create().xlsx.writeBuffer(), {[BOOK]: xml => xml.replace('<sheets>', `${protection}<sheets>`)});
    const wb = await load(buffer);
    expect((await write(wb)).text(BOOK)).to.match(new RegExp(`<workbookPr[^>]*>${protection.replace(/[+/]/g, '[$&]')}`));
    const copy = new ExcelJS.Workbook();
    copy.model = wb.model;
    expect((await write(copy)).text(BOOK)).to.include(protection);
  });

  it('is only there when the file has it', async () => {
    const wb = await load(await create().xlsx.writeBuffer());
    expect(wb.model).not.to.have.property('workbookProtection');
    expect((await write(wb)).text(BOOK)).not.to.include('workbookProtection');
  });
});

describe('the name of a filter', () => {
  const names = ({text}) =>
    [...text(BOOK).matchAll(/<definedName name="_xlnm._FilterDatabase" localSheetId="(\d+)" hidden="1">([^<]*)</g)].map(([, sheet, ref]) => [+sheet, ref]);
  const count = ({text}) => text(BOOK).split('FilterDatabase').length - 1;

  it('is in the file, for Excel sorts with it', async () => {
    const wb = create(['S', 'empty', "it's"]);
    const [one, , three] = wb.worksheets;
    one.autoFilter = {from: {row: 1, column: 1}, to: {row: 3, column: 2}};
    three.autoFilter = 'A1:B1';
    three.pageSetup.printArea = 'A1:B9';
    const expected = [[0, "'S'!$A$1:$B$3"], [2, "'it''s'!$A$1:$B$1"]].map(([i, ref]) => [i, ref.replace(/'/g, '&apos;')]);
    const file = await write(wb);
    expect(names(file)).to.deep.equal(expected);
    // once, after load and write too
    const again = await load(await wb.xlsx.writeBuffer());
    const file2 = await write(again);
    expect(names(file2)).to.deep.equal(expected);
    expect(count(file2)).to.equal(2);
    // and gone with the filter
    again.worksheets[0].autoFilter = null;
    const file3 = await write(again);
    expect(names(file3)).to.deep.equal(expected.slice(1));
    expect(count(file3)).to.equal(1);
  });

  it('is in the file of a streaming writer', async () => {
    const buffer = await streamed(wb => {
      const ws = wb.addWorksheet('S');
      ws.addRow([1]);
      ws.autoFilter = {from: 'A1', to: 'C1'};
      ws.commit();
    });
    expect(names(await check(buffer))).to.deep.equal([[0, '&apos;S&apos;!$A$1:$C$1']]);
  });
});
