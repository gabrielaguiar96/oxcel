// What the streaming writer got wrong in ExcelJS too.
const {PassThrough} = require('stream');
const {parts} = require('./oracle');

const ExcelJS = verquire('exceljs');

const SHEET = 'xl/worksheets/sheet1.xml';

// `work` fills a workbook. Gives its files as text, and `book`: the file, read again
const write = async (work, options) => {
  const chunks = [];
  const stream = new PassThrough();
  stream.on('data', chunk => chunks.push(chunk));
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, ...options});
  await work(wb);
  await wb.commit();
  const buffer = Buffer.concat(chunks);
  const files = await parts(buffer);
  Object.keys(files).forEach(name => {
    files[name] = files[name].toString();
  });
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(buffer);
  return {files, book};
};

describe('streaming writer, corrections', () => {
  describe('a sheet that is committed', () => {
    [
      ['addRow', ws => ws.addRow([2])],
      ['addRows', ws => ws.addRows([[2]])],
      ['getRow', ws => ws.getRow(5)],
      ['getCell', ws => ws.getCell('A5')],
      ['lastRow', ws => ws.lastRow],
      ['eachRow', ws => ws.eachRow(() => {})],
    ].forEach(([name, call]) => {
      it(`${name} says so`, async () => {
        const {book} = await write(wb => {
          const ws = wb.addWorksheet('Sales');
          ws.addRow([1]).commit();
          ws.commit();
          expect(() => call(ws)).to.throw(/"Sales".*committed/);
        });
        expect(book.getWorksheet('Sales').rowCount).to.equal(1);
      });
    });
  });

  it('addRows adds many rows and gives them back', async () => {
    const {book} = await write(wb => {
      const ws = wb.addWorksheet('a');
      ws.columns = [{key: 'x'}, {key: 'y'}];
      const rows = ws.addRows([[1, 2], {x: 3, y: 4}]);
      expect(rows.map(row => row.number)).to.deep.equal([1, 2]);
      rows[1].getCell(1).value = 5;
      rows[1].commit();
      ws.addRows([[6]]);
    });
    expect(book.getWorksheet('a').getSheetValues().slice(1).map(row => row.slice(1))).to.deep.equal([[1, 2], [5, 4], [6]]);
  });
});
