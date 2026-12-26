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
