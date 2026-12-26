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

  describe('what is set after addWorksheet', () => {
    const views = [{state: 'frozen', xSplit: 1, ySplit: 2}];

    it('views', async () => {
      const {book} = await write(wb => {
        const ws = wb.addWorksheet('a');
        ws.addRow([1]);
        ws.views = views;
        expect(ws.views).to.equal(views);
        ws.addRow([2]).commit();
      });
      expect(book.getWorksheet('a').views[0]).to.include({state: 'frozen', xSplit: 1, ySplit: 2});
    });

    it('views of a sheet without rows', async () => {
      const {book, files} = await write(wb => {
        wb.addWorksheet('a').views = views;
      });
      expect(book.getWorksheet('a').views[0]).to.include({state: 'frozen', ySplit: 2});
      expect(files[SHEET].match(/<sheetViews>/g).length).to.equal(1);
    });

    it('properties and pageSetup', async () => {
      const {files} = await write(wb => {
        const ws = wb.addWorksheet('a');
        ws.properties.tabColor = {argb: 'FF00FF00'};
        ws.properties.defaultRowHeight = 30;
        ws.pageSetup.fitToPage = true;
        ws.addRow([1]).commit();
      });
      expect(files[SHEET]).to.include('<tabColor rgb="FF00FF00"/>');
      expect(files[SHEET]).to.include('defaultRowHeight="30"');
      expect(files[SHEET]).to.include('fitToPage="1"');
    });

    it('keeps the order of the files', async () => {
      const {files} = await write(wb => {
        const [a, b] = [wb.addWorksheet('a'), wb.addWorksheet('b')];
        b.addRow([1]).commit();
        a.addRow([1]).commit();
      });
      expect(Object.keys(files).filter(name => /sheet\d/.test(name))).to.deep.equal([SHEET, 'xl/worksheets/sheet2.xml']);
    });
  });

  it('calcProperties of the workbook', async () => {
    const {files} = await write(wb => {
      wb.calcProperties.fullCalcOnLoad = true;
      wb.addWorksheet('a');
    });
    expect(files['xl/workbook.xml']).to.match(/<calcPr [^>]*fullCalcOnLoad="1"/);
  });

  describe('rich text', () => {
    const rich = (a, b) => ({richText: [{font: {bold: true}, text: a}, {text: b}]});
    [true, false].forEach(useSharedStrings => {
      it(`is not the same in all the cells, ${useSharedStrings ? 'with' : 'without'} shared strings`, async () => {
        const again = rich('one', 'more');
        const {book, files} = await write(
          wb => {
            const ws = wb.addWorksheet('a');
            const values = [rich('Bold', ' regular'), rich('Just', ' another'), rich('Bold', ' regular'), '[object Object]'];
            values.forEach(value => ws.addRow([value]).commit());
            // the same object with another text
            ws.addRow([again]).commit();
            again.richText[0].text = 'changed';
            ws.addRow([again]).commit();
          },
          {useSharedStrings, useStyles: true}
        );
        const texts = [1, 2, 3, 4, 5, 6].map(i => book.getWorksheet('a').getCell(i, 1).text);
        expect(texts).to.deep.equal(['Bold regular', 'Just another', 'Bold regular', '[object Object]', 'onemore', 'changedmore']);
        expect(book.getWorksheet('a').getCell('A2').value).to.deep.equal(rich('Just', ' another'));
        if (useSharedStrings) expect(files['xl/sharedStrings.xml'].match(/<si>/g).length).to.equal(5);
      });
    });
  });
});
