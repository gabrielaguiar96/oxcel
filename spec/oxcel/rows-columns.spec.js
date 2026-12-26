// Rows and columns: hidden ones without cells, widths, and `columns` as an array.
const vm = require('vm');
const {PassThrough} = require('stream');
const {load, partOf, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');

const sheet = (rows = [], options) => {
  const worksheet = new ExcelJS.Workbook().addWorksheet('S', options);
  worksheet.addRows(rows);
  return worksheet;
};
const xmlOf = worksheet => partOf(worksheet.workbook, SHEET);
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

  it('take arrays and dates of another context, as in Jest or Node-RED', async () => {
    const run = code => vm.runInNewContext(code);
    const worksheet = sheet();
    worksheet.addRow(run('[1, "a", new Date(1.6e12)]'));
    worksheet.addRows(run('[[2, "b"], [, "sparse"]]'));
    worksheet.insertRow(2, run('["in"]'));
    worksheet.getRow(5).values = run('var a = []; a[2] = 5; a');
    expect(worksheet.getSheetValues().slice(1)).to.deep.equal([
      [, 1, 'a', new Date(1.6e12)],
      [, 'in'],
      [, 2, 'b'],
      [, 'sparse'],
      [, , 5],
    ]);
    worksheet.columns = run('[{header: ["one", "two"]}]');
    expect(worksheet.getCell('A2').value).to.equal('two');
    expect((await again(worksheet)).getCell('C1').value).to.deep.equal(new Date(1.6e12));
  });
});

describe('columns', () => {
  const widthsOf = async worksheet => ((await xmlOf(worksheet)).match(/<col [^>]*>/g) || []).map(col => /min="(\d+)"/.exec(col)[1] + (/ width="([^"]*)/.exec(col) || []).join());

  it('have the width that the user says, also if it is 9', async () => {
    const worksheet = sheet([[1, 2, 3, 4]], {properties: {defaultColWidth: 20}});
    worksheet.columns = [{width: 9}, {key: 'k'}, {style: {font: {bold: true}}}, {width: 8}, {}];
    worksheet.getColumn(5).width = 9;
    expect(worksheet.columns.map(({width}) => width)).to.deep.equal([9, 9, 9, 8, 9]);
    const expected = ['1 width="9,9', '3 width="20,20', '4 width="8,8', '5 width="9,9'];
    expect(await widthsOf(worksheet)).to.deep.equal(expected);
    expect(await widthsOf(await again(worksheet))).to.deep.equal(expected);
    const plain = sheet([[1]]);
    plain.columns = [{header: 'a', key: 'a'}, {key: 'b'}];
    expect(await widthsOf(plain)).to.deep.equal([]);
  });

  it('have no width that Excel cannot read', async () => {
    const worksheet = sheet();
    worksheet.columns = ['20px', 300, '12.5', -5, NaN, 255].map(width => ({width}));
    expect(await widthsOf(worksheet)).to.deep.equal(['1', '2 width="255,255', '3 width="12.5,12.5', '4', '5', '6 width="255,255']);
  });

  it('can be pushed', async () => {
    const worksheet = sheet();
    worksheet.columns = [{key: 'a', header: 'A'}];
    expect(worksheet.columns.push({key: 'b', header: 'B', width: 30}, {key: 'c'})).to.equal(3);
    worksheet.addRow({a: 1, b: 2, c: 3});
    expect(worksheet.getRow(1).values.slice(1)).to.deep.equal(['A', 'B']);
    expect(worksheet.getRow(2).values.slice(1)).to.deep.equal([1, 2, 3]);
    expect(await widthsOf(worksheet)).to.deep.equal(['2 width="30,30']);
    const copy = await again(worksheet);
    copy.columns.push({key: 'd', header: 'D'});
    expect(copy.getCell('D1').value).to.equal('D');
    const row = await streamed(ws => {
      ws.columns = [];
      ws.columns.push({key: 'a'}, {key: 'b'});
      ws.addRow({b: 'x'});
    });
    expect(row.getCell('B1').value).to.equal('x');
  });
});
