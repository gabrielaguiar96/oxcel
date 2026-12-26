// Nothing gets lost: all the parts, elements and attributes of a file are there after load and write.
// What may go is in lost.js, with a reason.
const {check} = require('./package');
const {lostOf} = require('./lost');
const {corpus} = require('./oracle');
const {load, write, all, features, sheetText, MACROS} = require('./kept');

const ExcelJS = verquire('exceljs');

describe('nothing gets lost', function() {
  this.timeout(60000);

  it('of a file with everything', async () => {
    const buffer = await all();
    const wb = await load(buffer);
    expect(features(wb)).to.deep.equal(['signatures']);
    const file = await write(wb);
    expect(lostOf(await check(buffer), file)).to.deep.equal([]);
    expect(features(wb)).to.deep.equal(['signatures']);
  });

  it('when it is written again, or after a second round', async () => {
    const buffer = await all();
    const wb = await load(buffer);
    await write(wb);
    const file = await write(wb);
    expect(lostOf(await check(buffer), file)).to.deep.equal([]);
    const second = await write(await load(await wb.xlsx.writeBuffer(MACROS)));
    expect(lostOf(file, second)).to.deep.equal([]);
  });

  it('when the model was JSON, or is of another workbook', async () => {
    const buffer = await all();
    const wb = await load(buffer);
    const before = await check(buffer);
    const other = new ExcelJS.Workbook();
    // the dates and the pictures are what the user has to bring back
    other.model = JSON.parse(JSON.stringify(wb.model), (_key, value) =>
      /^\d{4}-\d\d-\d\dT[\d:.]+Z$/.test(value) ? new Date(value) : value
    );
    other.model.media.forEach(medium => (medium.buffer = Buffer.from(medium.buffer.data)));
    expect(lostOf(before, await write(other))).to.deep.equal([]);
    const third = new ExcelJS.Workbook();
    third.model = wb.model;
    expect(lostOf(before, await write(third))).to.deep.equal([]);
  });

  describe('of the files that people sent to ExcelJS', () => {
    // what is not there after a round, and why that is right
    const ALLOWED = {
      // the only rel of the sheet goes to a drawing with nothing in it
      'test-issue-1575.xlsx': [/^worksheet worksheet\/drawing@id=/, /^part .*drawing\+xml$/],
      // two cells with the same rule are two ranges
      'test-pr-1204.xlsx': [/dataValidation@sqref=E1 E4$/],
      // read as another formula and another text: a fault of ExcelJS
      'formulas.xlsx': [/f#_xlfn\.CONCAT/],
      'shared_string_with_escape.xlsx': [/#_x005F_x000D_$/],
    };
    // the original cannot read them, or its file has a theme that is not there
    const BROKEN = ['invalid-xml.xlsx', 'missing-bits.xlsx', 'dateIssue.xlsx', 'test-issue-163.xlsx', 'test-issue-176.xlsx', 'test-issue-771.xlsx'];
    corpus()
      .filter(({name}) => !BROKEN.includes(name))
      .forEach(({name, buffer}) => {
        it(name, async () => {
          const file = await write(await load(buffer), {});
          expect(lostOf(await check(buffer), file, ALLOWED[name])).to.deep.equal([]);
        });
      });
  });

  it('and nothing is kept of a file of oxcel or ExcelJS', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('a', {views: [{state: 'frozen', ySplit: 1}], pageSetup: {paperSize: 9}});
    ws.addTable({name: 'T', ref: 'A1', columns: [{name: 'x'}, {name: 'y'}], rows: [[1, 2]]});
    ws.getCell('D1').value = {richText: [{font: {bold: true}, text: 'x'}]};
    ws.getCell('D1').note = 'a note';
    ws.getColumn(5).width = 20;
    const {model} = await load(await wb.xlsx.writeBuffer());
    expect(model).not.to.have.property('preserved');
    expect(model.worksheets[0]).not.to.have.property('preserved');
  });

  it('and the user can ignore it', async () => {
    const wb = await load(await all(), {ignoreNodes: ['extLst', 'ignoredErrors', 'controls']});
    const text = sheetText(await write(wb), 'Data');
    expect(text).not.to.include('sparkline');
    expect(text).not.to.include('<ignoredErrors');
    expect(text).not.to.include('<control');
    expect(text).to.include('<cellWatches');
  });
});
