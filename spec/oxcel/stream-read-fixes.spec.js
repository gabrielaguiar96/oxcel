// What the streaming reader got wrong in ExcelJS too.
const fs = require('fs');
const os = require('os');
const path = require('path');
const {Readable} = require('stream');
const JSZip = require('jszip');
const {parts} = require('./oracle');

const ExcelJS = verquire('exceljs');

const FIRST = ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml', 'xl/styles.xml'];

// The file with other content, {name: xml => xml}, and with these files at its end
const change = async (buffer, changes = {}, last = []) => {
  const files = await parts(buffer);
  const zip = new JSZip();
  const place = name => (last.includes(name) ? 1 + last.indexOf(name) : 0);
  Object.keys(files)
    .sort((a, b) => place(a) - place(b))
    .forEach(name => {
      const content = changes[name] ? changes[name](files[name].toString()) : files[name];
      if (content !== undefined) zip.file(name, content, {createFolders: false});
    });
  return zip.generateAsync({type: 'nodebuffer'});
};

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-read-fixes-'));
const inputs = {
  'a stream': buffer => Readable.from([buffer], {objectMode: false}),
  'a file': buffer => {
    const filename = path.join(dir, 'a.xlsx');
    fs.writeFileSync(filename, buffer);
    return filename;
  },
};

// [{name, id, columns, rows}] of all the sheets
const read = async (input, options = {}) => {
  const sheets = [];
  for await (const ws of new ExcelJS.stream.xlsx.WorkbookReader(input, options)) {
    const rows = [];
    for await (const row of ws) rows.push(row);
    sheets.push({name: ws.name, id: ws.id, columns: ws.columns, rows});
  }
  return sheets;
};

const book = work => {
  const wb = new ExcelJS.Workbook();
  work(wb);
  return wb.xlsx.writeBuffer();
};

const SHEET = 'xl/worksheets/sheet1.xml';

describe('streaming reader, corrections', () => {
  Object.keys(inputs).forEach(kind => {
    const input = inputs[kind];

    describe(`names of the sheets, from ${kind}`, () => {
      const RELS = 'xl/_rels/workbook.xml.rels';
      const two = text =>
        book(wb => {
          wb.addWorksheet('One').addRow([text ? 'a' : 1]);
          wb.addWorksheet('Two').addRow([text ? 'b' : 2]);
        });
      const names = async buffer => (await read(input(buffer))).map(sheet => sheet.name);

      ['/xl/worksheets', './worksheets', '../xl/worksheets'].forEach(target => {
        it(`with the target ${target}`, async () => {
          const buffer = await change(await two(), {[RELS]: xml => xml.replace(/Target="worksheets/g, `Target="${target}`)});
          expect(await names(buffer)).to.deep.equal(['One', 'Two']);
        });
      });

      [true, false].forEach(text => {
        it(`with workbook.xml at the end of a file ${text ? 'with' : 'without'} texts`, async () => {
          const buffer = await change(await two(text), {}, ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/workbook.xml']);
          expect(await names(buffer)).to.deep.equal(['One', 'Two']);
        });
      });

      it('without a workbook.xml', async () => {
        const buffer = await change(await two(true), {'xl/workbook.xml': () => undefined});
        expect(await names(buffer)).to.deep.equal(['Sheet1', 'Sheet2']);
      });
    });

    it(`dates when the styles come after the sheet, from ${kind}`, async () => {
      const date = new Date(Date.UTC(2020, 0, 2));
      const buffer = await book(wb => {
        const ws = wb.addWorksheet('a');
        ws.addRow(['x', date]).getCell(2).numFmt = 'dd/mm/yyyy';
      });
      for (const last of [[SHEET], ['xl/styles.xml'], [SHEET, 'xl/styles.xml']]) {
        const [{rows}] = await read(input(await change(buffer, {}, last)), {styles: 'cache'});
        expect(rows[0].getCell(2).value).to.deep.equal(date);
      }
    });
  });

  it('the order of the files does not matter', async () => {
    const buffer = await book(wb => wb.addWorksheet('Data').addRow(['x', 1]));
    for (let i = 0; i < FIRST.length; i++) {
      const [{name, rows}] = await read(inputs['a stream'](await change(buffer, {}, FIRST.slice(i))), {styles: 'cache'});
      expect([name, rows[0].values.slice(1)]).to.deep.equal(['Data', ['x', 1]]);
    }
  });
});
