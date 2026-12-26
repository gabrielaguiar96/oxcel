// An .xls with a bad piece. The rest of the file is there, and `workbook.warnings` says what is not
const fs = require('fs');
const path = require('path');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;

const DATA = path.join(__dirname, 'data/xls');
const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const failure = bytes => load(bytes).then(() => 'no error', ({message}) => message);
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
// {name: {address: value}}
const cellsOf = workbook => {
  const sheets = {};
  workbook.eachSheet(sheet => {
    const cells = {};
    sheet.eachRow(row => row.eachCell(cell => (cells[cell.address] = cell.type === ExcelJS.ValueType.Formula ? cell.result : cell.text)));
    sheets[sheet.name] = cells;
  });
  return sheets;
};
const GLOBALS = [X.font('Arial'), X.font('Times'), X.xf(), X.xf({font: 1})];
const open = (records, more) => load(X.file([X.number(0, 0, 1), ...records, X.number(1, 0, 2, 1)], {globals: GLOBALS, ...more}));

(engine && engine.name === 'rust' ? describe : describe.skip)('an .xls that is damaged', () => {
  describe('reads the sheets', () => {
    const three = change => {
      const sheets = ['a', 'b', 'c'].map((name, i) => ({name, records: [X.number(0, 0, i)]}));
      change(sheets);
      return X.container({Workbook: X.stream({globals: GLOBALS, sheets})});
    };
    const CELLS = {a: {A1: '0'}, b: {A1: '1'}, c: {A1: '2'}};

    it('that are not where the file says, if all of them are there', async () => {
      for (const at of [3, 0x7fffffff]) {
        const workbook = await load(three(sheets => (sheets[1].at = at)));
        expect(cellsOf(workbook)).to.deep.equal(CELLS);
        expect(warningsOf(workbook)).to.deep.equal([['repairs', 1]]);
      }
      // a chart in a sheet is not one of them
      const chart = [X.BOF(0x20), X.EOF];
      const workbook = await load(three(sheets => sheets.forEach(sheet => Object.assign(sheet, {at: 5, records: [...chart, ...sheet.records]}))));
      expect(cellsOf(workbook)).to.deep.equal(CELLS);
    });

    it('with a new name, if theirs is empty, cut or that of another one', async () => {
      const workbook = await load(three(sheets => sheets.forEach((sheet, i) => (sheet.name = ['Sheet1', 'SHEET1', ''][i]))));
      expect(cellsOf(workbook)).to.deep.equal({Sheet1: CELLS.a, Sheet2: CELLS.b, Sheet3: CELLS.c});
      expect(warningsOf(workbook)).to.deep.equal([['sheetNames', 2]]);
      await load(await workbook.xlsx.writeBuffer());
    });

    it('also if the file is only a sheet, with the bytes of its kind the wrong way around', async () => {
      const start = record(0x809, u16(0, 0x1000, 0, 0));
      const text = record(0x204, u16(1, 0, 0, 3), Buffer.from('abc'));
      expect(cellsOf(await load(cat(start, X.number(0, 0, 1), text, X.EOF)))).to.deep.equal({Sheet1: {A1: '1', A2: 'abc'}});
    });
  });

  it('goes on after a record with a length that is not possible', async () => {
    const bytes = X.file([X.number(0, 0, 1, 1)], {globals: GLOBALS, after: Array.from({length: 8}, () => record(0x8c, u16(1, 1)))});
    const at = bytes.indexOf(X.xf({font: 1}));
    bytes[at + 3] = 0x98;
    const workbook = await load(bytes);
    expect(cellsOf(workbook)).to.deep.equal({Sheet1: {A1: '1'}});
    // the formats of the cells keep their numbers
    expect(workbook.worksheets[0].getCell('A1').font.name).to.equal('Times');
    expect(warningsOf(workbook)).to.deep.equal([['repairs', 1]]);
  });

  it('does not make a date of a number, if a part of its format is not there', async () => {
    const cut = record(0x41e, u16(164), u16(10, 0).subarray(0, 3), Buffer.from('dd'));
    const workbook = await load(X.file([X.number(0, 0, 5)], {globals: [X.font('Arial'), cut, X.xf({format: 164})]}));
    expect(workbook.worksheets[0].getCell('A1').value).to.equal(5);
    expect(warningsOf(workbook)).to.deep.equal([['styles', 1]]);
  });

  it('keeps the numbers of the fonts and of the names, if one of them is not good', async () => {
    const font = record(0x31, u16(200, 0));
    const fonts = await load(X.file([X.number(0, 0, 1), X.number(1, 0, 2, 1)], {globals: [font, X.font('Times'), X.xf(), X.xf({font: 1})]}));
    expect(['A1', 'A2'].map(address => fonts.worksheets[0].getCell(address).font.name)).to.deep.equal(['Arial', 'Times']);
    expect(warningsOf(fonts)).to.deep.equal([['styles', 1]]);

    const name = (text, size = text.length) => record(0x18, u16(0), u8(0, size), u16(3, 0, 0), u8(0, 0, 0, 0), X.characters(text), u8(0x1e, 7, 0));
    const uses = id => X.formula(0, 0, cat(u8(0x23), u32(id)), X.f64(7));
    const names = await load(X.file([uses(2)], {after: [name('bad', 90), name('good')]}));
    expect(names.worksheets[0].getCell('A1').formula).to.equal('good');
    expect(warningsOf(names)).to.deep.equal([['definedNames', 1]]);
  });

  it('says what is not there', async () => {
    const text = X.text16('abc').subarray(0, -2);
    const cases = {
      sizes: [record(0x208, u16(0, 0, 1)), record(0x7d, u16(0, 0))],
      headers: [record(0x14, text), record(0x15, text)],
      comments: [record(0x1c, u16(0, 0, 0)), record(0x1c, u16(0, 0, 0, 1), text)],
      shapes: [record(0x5d, u16(0x15, 18)), record(0xec, u16(0xf, 0xf002), u32(90))],
      shapeParts: [record(0x1b6, u16(0, 0, 0)), record(0x1b6, u16(0, 0, 0, 0, 0, 5, 8, 0, 0))],
      repairs: [record(0xa1, u16(9)), record(0x1b, u16(3, 1, 0, 255))],
    };
    for (const feature of Object.keys(cases)) {
      const workbook = await open(cases[feature]);
      expect(cellsOf(workbook), feature).to.deep.equal({Sheet1: {A1: '1', A2: '2'}});
      expect(warningsOf(workbook)).to.deep.equal([[feature, 2]]);
      workbook.warnings.forEach(({message}) => expect(message, feature).to.be.a('string'));
      await load(await workbook.xlsx.writeBuffer());
    }
  });

  // every kind of record that has no cells, cut at some places. What follows it stays where it was
  const CELLS = new Set([0x06, 0x0a, 0x3c, 0x85, 0xbd, 0xbe, 0xd6, 0xfc, 0xfd, 0x201, 0x203, 0x204, 0x205, 0x207, 0x27e, 0x809]);
  const FORMAT = 0x41e;
  ['page', 'rules', 'objects', 'controls', 'shapes', 'charts'].forEach(name => {
    it(`has its cells if a record is cut: ${name}`, async () => {
      const stream = X.workbookOf(fs.readFileSync(path.join(DATA, `${name}.xls`)));
      const good = cellsOf(await load(X.container({Workbook: stream})));
      const seen = new Set();
      let next;
      for (let at = 0; at < stream.length; at = next) {
        const [kind, size] = [stream.readUInt16LE(at), stream.readUInt16LE(at + 2)];
        next = at + 4 + size;
        if (CELLS.has(kind) || kind === FORMAT || size < 4 || seen.has(kind)) continue;
        seen.add(kind);
        for (const left of new Set([0, Math.floor((size - 4) / 2), size - 4])) {
          const bytes = Buffer.from(stream);
          bytes.writeUInt16LE(left, at + 2);
          u16(0xc1, size - left - 4).copy(bytes, at + 4 + left);
          const workbook = await load(X.container({Workbook: bytes}));
          expect(cellsOf(workbook), `${kind} ${left}`).to.deep.equal(good);
          await workbook.xlsx.writeBuffer();
        }
      }
      expect(seen.size).to.be.above(20);
    });
  });

  describe('gives an error', () => {
    it('if some of its data is not there', async () => {
      expect(await failure(X.file([record(0x203, u16(0, 0, 0))]))).to.match(/a cell is cut/);
    });

    it('that says what the file is, if it is of another program or too old', async () => {
      const graph = X.stream({sheets: [{name: 'a', kind: 2, records: []}]});
      const at = graph.lastIndexOf(X.BOF(0x10).subarray(0, 4));
      graph.writeUInt16LE(0x8000, at + 6);
      expect(await failure(X.container({Workbook: graph}))).to.equal('The file is a chart of Microsoft Graph, not a workbook of Excel');
      for (const start of [record(0x09, u16(2, 0x10)), record(0x209, u16(0, 0x10, 0)), record(0x409, u16(0, 0x10, 0))]) {
        expect(await failure(cat(start, X.EOF))).to.match(/^The \.xls file is from Excel 4\.0 or older/);
      }
    });
  });
});
