// An .xls with a bad piece. The rest of the file is there, and `workbook.warnings` says what is not
const fs = require('fs');
const path = require('path');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {readRows, listSheets} = ExcelJS;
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
// how many rows `readRows` gives, or its error
const rowsOf = async (bytes, options) => {
  let count = 0;
  try {
    for await (const {rows} of readRows(bytes, options)) count += rows.length;
  } catch (error) {
    return error;
  }
  return count;
};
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

    it('that are in the place of another one, or of a chart in it', async () => {
      const inner = [X.BOF(0x20), X.EOF];
      const sheets = ['a', 'b', 'c'].map((name, i) => ({name, records: [...inner, X.number(0, 0, i)]}));
      const good = X.stream({globals: GLOBALS, sheets});
      const at = [0, 1, 2].map(i => good.indexOf(cat(u16(0x85, 9))) + 4 + i * 13);
      const place = i => good.readUInt32LE(at[i]);
      const change = (i, to) => {
        const bytes = Buffer.from(good);
        bytes.writeUInt32LE(to, at[i]);
        return bytes;
      };
      const chart = place(0) + X.BOF(0x10).length;
      for (const bytes of [change(1, place(0)), change(0, place(1)), change(1, chart)]) {
        const workbook = await load(X.container({Workbook: bytes}));
        expect(cellsOf(workbook)).to.deep.equal(CELLS);
        expect(warningsOf(workbook)).to.deep.include(['repairs', 1]);
      }
      // without the end of the last one
      const last = place(2) - good.length;
      expect(await failure(X.container({Workbook: change(1, place(0)).subarray(0, last)}))).to.match(/two sheets are in the same place$/);
      expect(await failure(X.container({Workbook: change(1, chart).subarray(0, last)}))).to.match(/a sheet is not where the file says$/);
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

  // the number at `offset` of this record gets another value
  const change = (bytes, piece, offset, value) => {
    const at = bytes.indexOf(piece);
    expect(at).to.be.above(0);
    bytes.writeUInt16LE(value, at + offset);
    return bytes;
  };
  // so many records come after the last cell
  const REST = Array.from({length: 8}, () => record(0x8c, u16(1, 1)));

  describe('knows the right length of a record that has another one', () => {
    it('if it is a cell format, and the others keep their numbers', async () => {
      for (const size of [0x9814, 44, 2]) {
        const bytes = X.file([X.number(0, 0, 1, 1)], {globals: [...GLOBALS, X.xf()], after: REST});
        const workbook = await load(change(bytes, X.xf({font: 1}), 2, size));
        expect(cellsOf(workbook)).to.deep.equal({Sheet1: {A1: '1'}});
        expect(workbook.worksheets[0].getCell('A1').font.name).to.equal('Times');
        expect(warningsOf(workbook)).to.deep.equal([['repairs', 1]]);
      }
    });

    it('if it is a cell, and the one after it is there too', async () => {
      const cells = {
        number: [X.number(0, 0, 1), 14],
        formula: [X.formula(0, 0, u8(0x1e, 1, 0), {result: 1}), 25],
        text: [X.label(0, 0, '1'), 10],
      };
      for (const name of Object.keys(cells)) {
        const [cell, size] = cells[name];
        expect(cell.length, name).to.equal(size + 4);
        const bytes = X.file([cell, X.number(1, 0, 2), ...REST]);
        const workbook = await load(change(bytes, cell, 2, size + 18));
        const {A1, ...others} = cellsOf(workbook).Sheet1;
        expect([String(A1), others], name).to.deep.equal(['1', {A2: '2'}]);
        expect(warningsOf(workbook), name).to.deep.equal([['repairs', 1]]);
      }
    });
  });

  it('knows records that newer programs write', async () => {
    for (const kind of [0x8c8, 0x8ff]) {
      const workbook = await open([record(kind, u16(kind, 0), Buffer.alloc(16))]);
      expect(warningsOf(workbook)).to.deep.equal([]);
    }
    // it has no place for a cell
    expect(warningsOf(await open([record(0x4aaa, Buffer.alloc(16, 0xff))]))).to.deep.equal([['repairs', 1]]);
    // and a text of a formula that has none
    const workbook = await open([X.formula(0, 1, u8(0x1e, 1, 0)), record(0x207, X.text16('abc'))]);
    expect(cellsOf(workbook).Sheet1).to.deep.equal({A1: '1', B1: 0, A2: '2'});
  });

  it('knows an object and a chart that are between the cells', async () => {
    const box = [X.art(0xf002, 0, 15, X.art(0xf004, 0, 15, X.art(0xf00a, 1, 2, u32(1025, 0xa00)), X.art(0xf011, 0, 0)))];
    for (const between of [[record(0x5d, u16(0x15, 18, 8, 1, 0x6011), Buffer.alloc(12), u32(0))], [record(0xec, ...box)], [X.BOF(0x20), X.EOF]]) {
      const workbook = await load(X.file([X.number(0, 0, 1), ...between, X.number(4000, 0, 2)], {globals: [...GLOBALS, ...Array.from({length: 40}, () => X.xf())]}));
      expect(cellsOf(workbook)).to.deep.equal({Sheet1: {A1: '1', A4001: '2'}});
    }
  });

  it('reads a formula with the number that its record had before Excel 5.0', async () => {
    for (const kind of [0x206, 0x406]) {
      const old = X.formula(0, 0, u8(0x1e, 3, 0), {result: 3});
      old.writeUInt16LE(kind, 0);
      const workbook = await open([old]);
      expect(workbook.worksheets[0].getCell('A1').value).to.deep.equal({formula: '3', result: 3});
      expect(warningsOf(workbook)).to.deep.equal([]);
    }
  });

  describe('opens without a cell format or a number format', () => {
    const DATE = X.format(164, 'dd/mm/yyyy');
    // cut in its text, and without its number
    const CUT = [record(0x41e, u16(164), u8(10, 0, 0), Buffer.from('dd')), record(0x41e, u16(164)), record(0x41e, u8(164))];
    const FONTS = [X.font('Arial')];
    const WRONG = /the format is not there or may be a wrong one, in the cell A1 of the sheet "Sheet1"$/;

    it('only if no cell uses it', async () => {
      for (const cut of CUT) {
        const globals = [...FONTS, cut, X.xf(), X.xf({format: 164})];
        const workbook = await load(X.file([X.number(0, 0, 5)], {globals}));
        expect(workbook.worksheets[0].getCell('A1').value).to.equal(5);
        expect(warningsOf(workbook)).to.deep.equal([['styles', 1]]);
        expect(await failure(X.file([X.number(0, 0, 5, 1)], {globals}))).to.match(WRONG);
      }
    });

    it('only if no cell uses one of those after it', async () => {
      // one of them has another kind, so those after it have the number of the one before
      for (const kind of [0xe2, 0x40e0]) {
        const lost = X.xf();
        lost.writeUInt16LE(kind, 0);
        const globals = [...FONTS, DATE, X.xf(), lost, X.xf({format: 164}), X.xf()];
        const workbook = await load(X.file([X.number(0, 0, 5)], {globals}));
        expect(workbook.worksheets[0].getCell('A1').value).to.equal(5);
        expect(workbook.warnings.map(({feature}) => feature)).to.include('styles');
        for (const style of [1, 2, 3]) expect(await failure(X.file([X.number(0, 0, 5, style)], {globals}))).to.match(WRONG);
        // a cell without a value too
        expect(await failure(X.file([record(0x201, u16(0, 0, 1))], {globals}))).to.match(WRONG);
      }
    });

    it('and with what is left of its looks', async () => {
      const cut = record(0xe0, u16(0, 164, 1));
      const workbook = await load(X.file([X.number(0, 0, 5, 1)], {globals: [...FONTS, DATE, X.xf(), cut, X.xf()]}));
      expect(workbook.worksheets[0].getCell('A1').value).to.be.an.instanceof(Date);
      expect(warningsOf(workbook)).to.deep.equal([['styles', 1]]);
      const none = [...FONTS, X.xf(), record(0xe0, u16(0)), X.xf()];
      expect(warningsOf(await load(X.file([X.number(0, 0, 5, 2)], {globals: none})))).to.deep.equal([['styles', 1]]);
      expect(await failure(X.file([X.number(0, 0, 5, 1)], {globals: none}))).to.match(WRONG);
    });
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
  const CELLS = [0x06, 0x0a, 0x3c, 0x85, 0xbd, 0xbe, 0xd6, 0xfc, 0xfd, 0x201, 0x203, 0x204, 0x205, 0x207, 0x221, 0x27e, 0x4bc, 0x809];
  // the cells need these, and what is left of a row looks like a cell
  const NEEDED = new Set([...CELLS, 0xe0, 0x208, 0x41e]);
  ['page', 'rules', 'objects', 'controls', 'shapes', 'charts'].forEach(name => {
    it(`has its cells if a record is cut: ${name}`, async () => {
      const stream = X.workbookOf(fs.readFileSync(path.join(DATA, `${name}.xls`)));
      const good = cellsOf(await load(X.container({Workbook: stream})));
      const seen = new Set();
      let next;
      for (let at = 0; at < stream.length; at = next) {
        const [kind, size] = [stream.readUInt16LE(at), stream.readUInt16LE(at + 2)];
        next = at + 4 + size;
        if (NEEDED.has(kind) || size < 4 || seen.has(kind)) continue;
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
    const CLEAR = 'The .xls file is damaged or incomplete: ';
    const BIG = Object.assign(Buffer.from(record(0x14, X.text16('a'))));
    BIG.writeUInt16LE(9000, 2);
    const whole = X.formula(1, 1, u8(0x1e, 1, 0));
    const TEXT = cat(u8(0, 0, 0, 0, 0, 0), u16(0xffff));
    const NOT_CELL = 'a record that is not a cell is where one should be';
    const IN = {
      'a cell is cut, after the cell A1': record(0x203, u16(1)),
      'a cell is cut, in the cell B2': record(0x203, u16(1, 1, 0)),
      // a part of its formula
      'a cell is cut, in the cell B2 ': cat(u16(6, whole.length - 5), whole.subarray(4, -1)),
      'a cell is cut, after the cell A1 ': record(0x4bc, u16(0, 0), u8(0, 0, 0, 1), u16(9), u8(0x1e)),
      'the text of a cell is not there, in the cell B2': X.shared(1, 1, 7),
      'the text of a formula is not there, in the cell B2': X.formula(1, 1, u8(0x1e, 1, 0), {result: TEXT}),
      'the text of a formula is not there, in the cell B2 ': cat(X.formula(1, 1, u8(0x1e, 1, 0), {result: TEXT}), X.formula(2, 1, u8(0x1e, 1, 0))),
      // of a kind that Excel does not have, that is of the workbook, or that has two bytes
      [`${NOT_CELL}, after the cell A1`]: record(0x4203, u16(1, 1, 0), X.f64(1)),
      [`${NOT_CELL}, after the cell A1 `]: record(0xfc, u16(1, 1, 0), X.f64(1)),
      [`${NOT_CELL}, after the cell A1  `]: record(0xdd, u16(1, 1, 0), X.f64(1)),
      // or that has the place of a cell, which only the next one shows
      [`${NOT_CELL}, in the cell F6`]: record(0x23e, u16(1, 1, 0), X.f64(1)),
      [`${NOT_CELL}, in the cell A1`]: record(0x3c, u16(1, 1, 0), X.f64(1)),
      'a text is not that of a formula, in the cell A1': record(0x207, u16(1, 1, 0), X.f64(1)),
      'the end is not where it should be, after the cell A1': record(0x0a, u16(1, 1, 0), X.f64(1)),
      'a record has a wrong length, after the cell A1': BIG,
      'a record has a wrong length, after the cell A1 ': cat(u16(0x203, 15, 1, 1, 0), X.f64(1), u8(1, 2, 3)),
      'the format is not there or may be a wrong one, in the cell B2': X.number(1, 1, 5, 2),
    };

    it('that says the sheet and the cell, if some of its data is not there', async () => {
      for (const what of Object.keys(IN)) {
        const sheets = [{name: 'good', records: [X.number(0, 0, 1)]}, {name: 'a "b"\n1', records: [X.number(0, 0, 1), IN[what], X.number(5, 5, 1)]}];
        const bytes = X.container({Workbook: X.stream({globals: GLOBALS, sheets})});
        const error = await load(bytes).then(() => ({}), found => found);
        expect(error.message).to.equal(`${CLEAR}${what.trim()} of the sheet "a "b"\n1"`);
        expect(error.part).to.equal('Workbook/a "b"\n1');
        // the other sheet is whole
        const {code, part, message} = await rowsOf(bytes);
        expect({code, part, message}).to.deep.equal({code: 'OXCEL_INVALID_FILE', part: error.part, message: error.message});
        expect(await rowsOf(bytes, {sheets: ['good']})).to.equal(1);
      }
    }).timeout(60000);

    it('that says the part, if something that all of the sheets need is not there', async () => {
      const strange = (kind, data) => record(kind | 0x4000, data);
      const good = {name: 'a', records: [X.number(0, 0, 1)]};
      const cases = [
        [{globals: [...GLOBALS, record(0x22, u8(1))]}, /the first year of its dates is cut$/],
        [{globals: [...GLOBALS, strange(0x22, u16(1)), record(0x0e, u16(1))]}, /the first year of its dates is not there$/],
        [{globals: [GLOBALS[0], record(0xe0, u16(0, 0, 1), Buffer.alloc(10)), record(0x5c, u8(0)), strange(0x42, u16(1251))], version: 0x500}, /the kind of its characters is not there$/],
        [{after: [record(0x0a, u16(1))]}, /the end is not where it should be$/],
        [{globals: [...GLOBALS, record(0x42)], version: 0x500}, /the kind of its characters is cut$/],
        [{after: [record(0xfc, u32(1, 1), u16(5), u8(8))]}, /the list of texts is cut$/],
        [{globals: [...GLOBALS, BIG]}, /a record has a wrong length$/],
      ];
      for (const [more, message] of cases) {
        const error = await load(X.container({Workbook: X.stream({globals: GLOBALS, sheets: [good], ...more})})).then(() => ({}), found => found);
        expect(error.message).to.match(message);
        expect(error.part).to.equal('Workbook');
      }
    });

    it('if a sheet is not in the list of sheets', async () => {
      const sheets = ['a', 'b', 'c'].map(name => ({name, records: [X.number(0, 0, 1)]}));
      const stream = X.stream({globals: GLOBALS, sheets});
      const at = stream.indexOf(cat(u16(0x85, 9))) + 13;
      expect(stream.readUInt16LE(at)).to.equal(0x85);
      const strange = Buffer.from(stream);
      strange.writeUInt16LE(0x4085, at);
      expect(await failure(X.container({Workbook: strange}))).to.equal(`${CLEAR}a sheet is not in the list of sheets`);
      expect(await listSheets(X.container({Workbook: strange})).catch(({code}) => code)).to.equal('OXCEL_INVALID_FILE');
      // also after a sheet with macros, that is not read
      const macros = X.stream({globals: GLOBALS, sheets: [{name: 'm', kind: 1, bof: 0x40, records: []}, ...sheets]});
      const first = macros.indexOf(cat(u16(0x85, 9))) + 13;
      for (const kind of [0x95, 0x4085]) {
        macros.writeUInt16LE(kind, first);
        expect(await failure(X.container({Workbook: macros}))).to.equal(`${CLEAR}a sheet is not in the list of sheets`);
      }
      // the first one has the second one inside
      const long = Buffer.from(stream);
      long.writeUInt16LE(9 + 13, at - 11);
      expect(await failure(X.container({Workbook: long}))).to.equal(`${CLEAR}the list of sheets has a wrong length`);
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
