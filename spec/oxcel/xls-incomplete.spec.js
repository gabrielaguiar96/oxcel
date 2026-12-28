// What `allowIncomplete` gives of an .xls that lacks a part, or has a bad one
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, f64, cat, record} = X;

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const LEFT = {allowIncomplete: true};
const errorOf = (bytes, options) => load(bytes, options).then(() => 'no error', error => error);
const GLOBALS = [X.font('Arial'), X.xf(), X.xf({format: 14})];
// those of the sheets, and those of the rest
const incompleteOf = workbook => workbook.warnings.filter(({feature, worksheet}) => feature === 'incomplete' && worksheet);
const restOf = workbook => workbook.warnings.filter(({feature, worksheet}) => feature === 'incomplete' && !worksheet);
const cellsOf = sheet => {
  const cells = {};
  sheet.eachRow(row => row.eachCell(cell => (cells[cell.address] = cell.value)));
  return cells;
};
const texts = (...list) => record(0xfc, u32(list.length, list.length), ...list.map(text => cat(u16(text.length), u8(0), Buffer.from(text, 'latin1'))));
const streamOf = (records, more = {}) =>
  X.stream({globals: GLOBALS, sheets: [{name: 'good', records: [X.number(0, 0, 7)]}, {name: 'Sales', records}], ...more});
const open = (records, more) => X.container({Workbook: streamOf(records, more)});

(engine && engine.name === 'rust' ? describe : describe.skip)('an .xls that is not complete', () => {
  const N = i => X.number(i, 0, i);
  const TEXT = u8(0, 0, 0, 0, 0, 0, 255, 255);
  const ONE = u8(0x1e, 1, 0);
  const cases = {
    'a cell that is cut': [[N(0), record(0x203, u16(1, 0, 0), u8(1)), N(2)], {A1: 0, A3: 2}, ['A2']],
    'cells side by side that are cut': [[N(0), record(0xbd, u16(1, 1, 0), u32(0), u16(5)), N(2)], {A1: 0, A3: 2}, ['B2']],
    'a formula that is cut': [[N(0), record(0x06, u16(1, 0, 0), f64(3), u16(0), u32(0), u16(9), u8(1)), N(2)], {A1: 0, A3: 2}, ['A2']],
    'a text that is not there': [[N(0), X.shared(1, 0, 1), X.shared(2, 0, 0)], {A1: 0, A3: 'one'}, ['A2'], {after: [texts('one')]}],
    'a number format that is not there': [[N(0), X.number(1, 0, 40000, 9), X.label(2, 0, 'a', 9)], {A1: 0, A2: 40000, A3: 'a'}, ['A2']],
    'the result of a formula that is not there': [
      [X.formula(0, 0, ONE, {result: TEXT}), X.formula(1, 0, ONE, {result: 5})],
      {A1: {formula: '1'}, A2: {formula: '1', result: 5}},
      ['A1'],
    ],
    'the result of a formula that is cut': [
      [X.formula(0, 0, ONE, {result: TEXT}), record(0x207, u16(9), u8(0, 65)), N(1)],
      {A1: {formula: '1'}, A2: 1},
      ['A1'],
    ],
  };
  Object.keys(cases).forEach(what => {
    it(`has all but ${what}`, async () => {
      const [records, values, cells, more] = cases[what];
      const bytes = open(records, more);
      const strict = await errorOf(bytes);
      expect(strict.message).to.match(/^The \.xls file is damaged or incomplete/);
      expect((await errorOf(bytes, {allowIncomplete: false})).message).to.equal(strict.message);
      const workbook = await load(bytes, LEFT);
      expect(cellsOf(workbook.getWorksheet('good'))).to.deep.equal({A1: 7});
      expect(cellsOf(workbook.getWorksheet('Sales'))).to.deep.equal(values);
      const [{message, lastCell, ...warning}, ...others] = incompleteOf(workbook);
      expect(others).to.deep.equal([]);
      expect(warning).to.deep.equal({feature: 'incomplete', worksheet: 'Sales', part: 'Workbook/Sales', count: 1, cells});
      expect(lastCell).to.match(/^A[23]$/);
      expect(message).to.match(/lacks at least 1 thing\./);
      expect(restOf(workbook)).to.deep.equal([]);
    });
  });

  it('gives no date for a number whose format is not there', async () => {
    const workbook = await load(open([X.number(0, 0, 40000, 1), X.number(1, 0, 40000, 9)]), LEFT);
    const sheet = workbook.getWorksheet('Sales');
    expect(sheet.getCell('A1').value).to.be.an.instanceof(Date);
    expect(sheet.getCell('A2').value).to.equal(40000);
  });

  it('takes no text from a list that is damaged, because the others may be wrong too', async () => {
    const list = record(0xfc, u32(2, 2), u16(3), u8(0), Buffer.from('one'), u16(9), u8(0), Buffer.from('two'));
    const workbook = await load(open([N(0), X.shared(1, 0, 0), X.shared(2, 0, 1)], {after: [list]}), LEFT);
    expect(cellsOf(workbook.getWorksheet('Sales'))).to.deep.equal({A1: 0});
    expect(incompleteOf(workbook)[0].cells).to.deep.equal(['A2', 'A3']);
  });

  it('has all the cells before the place where the file ends', async () => {
    const records = Array.from({length: 2000}, (_, i) => N(i));
    const stream = streamOf(records);
    const whole = X.container({Workbook: stream});
    const start = whole.length - stream.length;
    for (const size of [30000, 30001, 30010, 20000, 9999]) {
      // without the directory and the table of the sectors, that are at the end
      const bytes = whole.subarray(0, size);
      expect((await errorOf(bytes)).message).to.match(/damaged or incomplete/);
      const workbook = await load(bytes, LEFT);
      const cells = cellsOf(workbook.getWorksheet('Sales'));
      const count = Object.keys(cells).length;
      expect(count).to.be.within(Math.floor((size - start) / 18) - 200, 2000);
      Object.keys(cells).forEach(address => expect(cells[address]).to.equal(+address.slice(1) - 1));
      expect(restOf(workbook)).to.have.lengthOf(1);
      const [warning] = incompleteOf(workbook);
      expect(warning).to.include({worksheet: 'Sales', count: 1, lastCell: `A${count}`});
      expect(warning).not.to.have.property('cells');
      expect(warning.message).to.include(`The last cell that could be read is A${count}`);
    }
  });

  it('takes no cell from a sector of something else between those of the sheet', async () => {
    const whole = X.container({Workbook: streamOf(Array.from({length: 4000}, (_, i) => N(i)))});
    const middle = 512 * 60;
    // a table of the sectors that is not in use any more, as Excel leaves them, and other bytes
    const table = u32(...Array.from({length: 128}, (_, i) => (i % 40 ? 200 + i : 0xfffffffe)));
    const others = {table, zeros: Buffer.alloc(512), text: Buffer.alloc(512, 'some other text ')};
    for (const what of Object.keys(others)) {
      const bytes = cat(whole.subarray(0, middle), others[what], whole.subarray(middle, 512 * 90));
      const workbook = await load(bytes, LEFT);
      const cells = cellsOf(workbook.getWorksheet('Sales'));
      const count = Object.keys(cells).length;
      // what comes after the old table is there too
      expect(count, what).to.be.within(what === 'table' ? 2200 : 700, 4000);
      Object.keys(cells).forEach(address => expect(cells[address], what).to.equal(+address.slice(1) - 1));
      expect(incompleteOf(workbook), what).to.have.lengthOf(1);
    }
  });

  it('takes no long time for a file that says its table is somewhere else', async () => {
    const whole = X.container({Workbook: streamOf(Array.from({length: 2000}, (_, i) => N(i)))});
    // each sector after this looks like one of the table, and none of the 109 that the header names is there
    const bytes = cat(whole.subarray(0, 512 * 50), Buffer.alloc(16 * 1024 * 1024, 255));
    for (let i = 0; i < 109; i++) bytes.writeUInt32LE(0x00f00000 + i, 76 + 4 * i);
    const start = Date.now();
    const workbook = await load(bytes, LEFT);
    expect(Date.now() - start).to.be.below(3000);
    expect(workbook.getWorksheet('Sales').rowCount).to.be.above(500);
  });

  it('says that something else is not there, if the file has all the cells', async () => {
    const whole = open([N(0)]);
    const stream = streamOf([N(0)]);
    const bytes = whole.subarray(0, 512 + stream.length);
    const workbook = await load(bytes, LEFT);
    expect(cellsOf(workbook.getWorksheet('Sales'))).to.deep.equal({A1: 0});
    expect(incompleteOf(workbook)).to.deep.equal([]);
    const [{message, ...warning}] = restOf(workbook);
    expect(warning).to.deep.equal({feature: 'incomplete', part: 'Workbook', count: 1});
    expect(message).to.match(/at least 1 thing that is not in a cell/);
  });

  it('takes no other workbook, if the file has more than one and does not say which one is it', async () => {
    const [one, two] = [streamOf([N(0)]), X.stream({globals: GLOBALS, sheets: [{name: 'other', records: [N(1)]}]})];
    const padded = stream => cat(stream, Buffer.alloc(4096 - stream.length));
    const whole = X.container({Workbook: one, Other: two});
    expect(whole.indexOf(padded(two))).to.be.above(0);
    const strict = await errorOf(whole.subarray(0, 512 + 8192));
    expect((await errorOf(whole.subarray(0, 512 + 8192), LEFT)).message).to.equal(strict.message);
    // one of Excel 95 is the same workbook once more
    const old = X.stream({sheets: [{name: 'old', records: [N(1)]}], globals: [], version: 0x500});
    const both = X.container({Book: old, Workbook: one});
    const workbook = await load(both.subarray(0, 512 + 8192), LEFT);
    expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(['good', 'Sales']);
  });

  it('says that a sheet has none of its cells', async () => {
    const stream = streamOf([N(0)]);
    const at = stream.indexOf(X.BOF(0x10), stream.indexOf(X.BOF(0x10)) + 1);
    const whole = X.container({Workbook: stream});
    const workbook = await load(whole.subarray(0, 512 + at), LEFT);
    expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(['good', 'Sales']);
    expect(cellsOf(workbook.getWorksheet('Sales'))).to.deep.equal({});
    const [warning] = incompleteOf(workbook);
    expect(warning).to.include({worksheet: 'Sales', count: 1});
    expect(warning).not.to.have.property('lastCell');
  });

  it('has a list of 1,000 cells, and the count of all', async () => {
    const records = Array.from({length: 1500}, (_, i) => X.shared(i, 0, 0));
    const [warning] = incompleteOf(await load(open([X.number(1500, 0, 1), ...records]), LEFT));
    expect(warning.count).to.equal(1500);
    expect(warning.cells).to.have.lengthOf(1000);
    expect(warning.cells.slice(0, 2)).to.deep.equal(['A1', 'A2']);
  });

  it('changes nothing of a file that is good', async () => {
    const bytes = open([N(0), X.number(1, 0, 40000, 1)]);
    const [one, two] = [await load(bytes), await load(bytes, LEFT)];
    expect(two.warnings).to.deep.equal(one.warnings);
    const writeOf = workbook => Object.assign(workbook, {created: new Date(0), modified: new Date(0)}).xlsx.writeBuffer();
    expect(Buffer.compare(await writeOf(one), await writeOf(two))).to.equal(0);
  });

  it('is still an error if nothing of the data is there, or if it could be wrong', async () => {
    const same = async bytes => {
      const [strict, left] = [await errorOf(bytes), await errorOf(bytes, LEFT)];
      expect(left.message).to.equal(strict.message);
      expect(left.part).to.equal(strict.part);
    };
    // no cell
    await same(X.container({Workbook: X.stream({globals: GLOBALS, sheets: [{name: 'a', records: [X.shared(0, 0, 0)].slice(1).concat(record(0x203, u8(1)))}]})}));
    // cells, and nothing in them
    await same(open([X.shared(0, 0, 9)], {sheets: [{name: 'a', records: [X.shared(0, 0, 9), X.shared(1, 0, 9)]}]}));
    // the first year of the dates
    await same(open([N(0)], {globals: [...GLOBALS, record(0x22, u8(1))]}));
    // a password
    await same(open([N(0)], {globals: [record(0x2f, u16(0, 0, 0)), ...GLOBALS]}));
    // too many rows
    const cut = open([N(0), record(0x203, u16(1, 0, 0), u8(1)), ...Array.from({length: 20}, (_, i) => N(i + 2))]);
    expect((await errorOf(cut, {...LEFT, maxRows: 10})).message).to.match(/^Max row count/);
  });
});
