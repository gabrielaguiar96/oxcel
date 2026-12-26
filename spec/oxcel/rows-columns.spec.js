// Rows and columns: hidden ones without cells, widths, and `columns` as an array.
const {PassThrough} = require('stream');
const {load} = require('./patch');

const ExcelJS = verquire('exceljs');

const sheet = (rows = [], options) => {
  const worksheet = new ExcelJS.Workbook().addWorksheet('S', options);
  worksheet.addRows(rows);
  return worksheet;
};
const again = async worksheet => (await load(await worksheet.workbook.xlsx.writeBuffer())).getWorksheet('S');

const streamed = async work => {
  const stream = new PassThrough();
  const chunks = [];
  stream.on('data', chunk => chunks.push(chunk));
  const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
  work(workbook.addWorksheet('S'));
  await workbook.commit();
  return (await load(Buffer.concat(chunks))).getWorksheet('S');
};

describe('rows', () => {
  it('hidden or in a group are in the file without cells too', async () => {
    const hide = worksheet => {
      worksheet.getRow(2).hidden = true;
      worksheet.getRow(3).outlineLevel = 1;
      worksheet.getRow(5).hidden = true;
      worksheet.getRow(6);
    };
    const look = worksheet => [worksheet.rowCount, ...[1, 2, 3, 4, 5].map(n => [worksheet.getRow(n).hidden, worksheet.getRow(n).outlineLevel])];
    const expected = [5, [false, 0], [true, 0], [false, 1], [false, 0], [true, 0]];
    const worksheet = sheet([[1]]);
    hide(worksheet);
    const copy = await again(worksheet);
    expect(look(copy)).to.deep.equal(expected);
    expect(look(await again(copy))).to.deep.equal(expected);
    expect(look(await streamed(hide))).to.deep.equal(expected);
  });
});
