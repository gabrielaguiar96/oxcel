// Formulas of an .xls about a sheet that the new file does not have, and that the file has their last value.
//
// No program that is free writes a sheet with macros, so here they are as records.
const X = require('./xls-file');
const {load, write, sheetText} = require('./kept');

const ExcelJS = verquire('exceljs');
const {engine, strict} = verquire('engine');

const {u8, u16, cat, record} = X;
const styles = [X.font('Arial'), X.xf(), X.xf({format: 14})];
const refs = [record(0x1ae, u16(3, 0x401)), record(0x17, u16(3, 0, 1, 1, 0, 0, 0, 0, 2, 2))];
// without $
const at = (sheet, row, col) => cat(u8(0x3a), u16(sheet, row, col | 0xc000));
const [macro, own, other] = [0, 1, 2].map(sheet => at(sheet, 0, 0));
const nameOf = number => cat(u8(0x23), u16(number, 0));
const name = (value, tokens, sheet = 0) =>
  record(0x18, u16(0), u8(0, value.length), u16(tokens.length, 0, sheet), u8(0, 0, 0, 0), X.characters(value), tokens);
// a result that is no number: 0 for a text that comes next, 1 for true, 2 for an error, 3 for an empty text
const special = (kind, value = 0) => cat(u8(kind, 0, value, 0, 0, 0), u16(0xffff));

const MACRO = {name: 'Macro1', kind: 1, bof: 0x40, records: [X.number(0, 0, 7)]};
const fileOf = (records, {after = [], lost = MACRO} = {}) =>
  X.container({
    Workbook: X.stream({
      globals: [...styles, ...refs],
      sheets: [{name: 'Data', records}, lost, {name: 'Other', records: [X.number(0, 0, 1)]}],
      after,
    }),
  });
const PLAIN = {macros: false};
const cellsOf = (file, sheet = 'Data') => {
  const cells = {};
  for (const [, address, type, inside = ''] of sheetText(file, sheet).matchAll(/<c r="(\w+)"(?: s="\d+")?(?: t="(\w+)")?(?:\/>|>(.*?)<\/c>)/g)) {
    cells[address] = `${type || ''}${inside}`;
  }
  return cells;
};
const lostOf = ({warnings}) => warnings.filter(({feature}) => feature === 'formulas');

(engine && engine.name === 'rust' ? describe : describe.skip)('Formulas of an .xls about a sheet that is lost', () => {
  const ALL = [
    X.formula(0, 0, macro, {result: 7}),
    X.formula(0, 1, macro, {result: special(0)}),
    record(0x207, X.text16('a <b>')),
    X.formula(0, 2, macro, {result: special(1, 1)}),
    X.formula(0, 3, macro, {result: special(2, 42)}),
    X.formula(0, 4, macro, {result: special(3)}),
    X.formula(0, 5, macro, {result: 45000, style: 1}),
    X.formula(0, 6, other, {result: 1}),
    X.formula(0, 7, cat(own, macro, u8(3)), {result: 9}),
  ];

  it('have their last value in an .xlsx, and stay in the workbook', async () => {
    const wb = await load(fileOf(ALL));
    const before = wb.worksheets[0].getRow(1).values;
    expect(before[1]).to.deep.equal({formula: 'Macro1!A1', result: 7});
    const file = await write(wb, PLAIN);
    const cells = cellsOf(file);
    const strings = [...file.text('xl/sharedStrings.xml').matchAll(/<si><t[^>]*?(?:\/>|>(.*?)<\/t>)<\/si>/g)].map(([, text = '']) => text);
    const [, text] = /^s<v>(\d+)<\/v>$/.exec(cells.B1);
    const [, empty] = /^s<v>(\d+)<\/v>$/.exec(cells.E1);
    expect([strings[text], strings[empty]]).to.deep.equal(['a &lt;b&gt;', '']);
    expect(cells).to.deep.include({
      A1: '<v>7</v>',
      C1: 'b<v>1</v>',
      D1: 'e<v>#N/A</v>',
      F1: '<v>45000</v>',
      G1: '<f>Other!A1</f><v>1</v>',
      H1: '<v>9</v>',
    });
    expect(wb.worksheets[0].getRow(1).values).to.deep.equal(before);
    const [lost, ...more] = lostOf(wb);
    expect(more).to.deep.equal([]);
    expect(lost).to.deep.include({worksheet: 'Data', count: 7, cells: ['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'H1']});
    expect(lost.formulas).to.deep.equal([...Array(6).fill('Macro1!A1'), 'Data!A1+Macro1!A1']);
    const again = await load(await wb.xlsx.writeBuffer());
    expect(again.worksheets[0].getCell('F1').value).to.be.an.instanceof(Date);
  });

  it('stay in an .xlsm, before and after an .xlsx', async () => {
    const wb = await load(fileOf(ALL));
    const first = cellsOf(await write(wb));
    expect(first.A1).to.equal('<f>Macro1!A1</f><v>7</v>');
    expect(lostOf(wb)).to.deep.equal([]);
    await wb.xlsx.writeBuffer();
    await wb.xlsx.writeBuffer();
    expect(lostOf(wb).map(({count}) => count)).to.deep.equal([7]);
    expect(cellsOf(await write(wb))).to.deep.equal(first);
    expect(lostOf(wb)).to.deep.equal([]);
  });

  it('an .xlsm that becomes an .xlsx keeps them, as in ExcelJS', async () => {
    const wb = await load(await (await load(fileOf(ALL))).xlsx.writeBuffer({macros: true}));
    expect(cellsOf(await write(wb, PLAIN)).A1).to.equal('<f>Macro1!A1</f><v>7</v>');
    expect(lostOf(wb)).to.deep.equal([]);
  });

  it('are the same with JSZip', async function() {
    if (strict) this.skip();
    const wb = await load(fileOf(ALL));
    wb.worksheets[0].getCell('A2').value = {formula: 'Macro1!A5', result: 'new'};
    const cells = cellsOf(await write(wb, PLAIN));
    const lost = lostOf(wb);
    expect(cellsOf(await write(wb, {zip: {streamFiles: true}}))).to.deep.equal(cells);
    expect(lostOf(wb)).to.deep.equal(lost);
    expect(lost[0].count).to.equal(8);
  });

  it('is so for one with a name of that sheet, and not if there is another name', async () => {
    const after = [name('Run', macro), name('Good', other), name('Local', macro, 1), name('Local', other)];
    const records = [1, 2, 3].map(number => X.formula(number - 1, 0, nameOf(number), {result: number}));
    const wb = await load(fileOf(records, {after}));
    wb.getWorksheet('Other').getCell('B1').value = {formula: 'Local+1', result: 2};
    let file = await write(wb, PLAIN);
    expect(cellsOf(file)).to.deep.equal({A1: '<v>1</v>', A2: '<f>Good</f><v>2</v>', A3: '<v>3</v>'});
    expect(cellsOf(file, 'Other').B1).to.equal('<f>Local+1</f><v>2</v>');
    expect(lostOf(wb).map(({cells, formulas}) => [cells, formulas])).to.deep.equal([[['A1', 'A3'], ['Run', 'Local']]]);
    wb.definedNames.add('Other!$A$1', 'Fresh');
    wb.worksheets[0].getCell('A4').value = {formula: 'Fresh+Data!Run', result: 5};
    file = await write(wb, PLAIN);
    expect(cellsOf(file).A4).to.equal('<f>Fresh+Data!Run</f><v>5</v>');
  });

  it('is so for a sheet that is not read, also in an .xlsm', async () => {
    const lost = {name: 'It\'s côde', records: [], kind: 6, bof: 6};
    const after = [name('Run', macro)];
    const records = [X.formula(0, 0, macro, {result: 7}), X.formula(1, 0, nameOf(1), {result: 8}), X.formula(2, 0, other, {result: 1})];
    const wb = await load(fileOf(records, {lost, after}));
    expect(cellsOf(await write(wb))).to.deep.equal({A1: '<v>7</v>', A2: '<v>8</v>', A3: '<f>Other!A1</f><v>1</v>'});
    expect(lostOf(wb)[0]).to.deep.include({cells: ['A1', 'A2'], formulas: ['\'It\'\'s côde\'!A1', 'Run']});
  });

  it('is so for a name that has another form in an .xlsx', async () => {
    const records = [1, 2].map(number => X.formula(number - 1, 0, nameOf(number), {result: number}));
    for (const kind of [1, 6]) {
      const after = [name('TAX2010', macro), name('TAX2011', other)];
      const wb = await load(fileOf(records, {after, lost: {...MACRO, kind}}));
      expect(cellsOf(await write(wb, PLAIN))).to.deep.equal({A1: '<v>1</v>', A2: '<f>_TAX2011</f><v>2</v>'});
      expect(lostOf(wb).map(({cells, formulas}) => [cells, formulas])).to.deep.equal([[['A1'], ['_TAX2010']]]);
    }
  });

  it('is so for shared and array formulas and a merged cell, and a formula without a value stays', async () => {
    const wb = await load(fileOf([X.formula(0, 0, macro, {result: 7})]));
    const [sheet] = wb.worksheets;
    sheet.getCell('A2').value = {sharedFormula: 'A1', result: 8};
    sheet.getCell('B1').value = {formula: 'Macro1!A1:A2', shareType: 'array', ref: 'B1:B2', result: 3};
    sheet.getCell('B2').value = 4;
    sheet.getCell('C1').value = {formula: 'Macro1!A9'};
    sheet.getCell('D1').value = {formula: 'Macro1!A3', result: 'x'};
    sheet.mergeCells('D1:E1');
    const file = await write(wb, PLAIN);
    const cells = cellsOf(file);
    expect(cells).to.deep.include({A1: '<v>7</v>', A2: '<v>8</v>', B1: '<v>3</v>', B2: '<v>4</v>', C1: '<f>Macro1!A9</f>'});
    expect(cells.D1).to.match(/^s<v>\d+<\/v>$/);
    expect(lostOf(wb)[0]).to.deep.include({
      count: 4,
      cells: ['A1', 'B1', 'D1', 'A2'],
      formulas: ['Macro1!A1', 'Macro1!A1:A2', 'Macro1!A3', 'Macro1!A2'],
    });
  });

  it('nobody looks at each formula if none in the file is about it', async () => {
    const after = [name('Run', macro), name('Good', other), name('Uses', cat(nameOf(1), u8(0x14)))];
    const records = [X.formula(0, 0, other, {result: 1}), X.formula(1, 0, nameOf(2), {result: 2})];
    const lostIn = async (more = []) => {
      const wb = await load(fileOf([...records, ...more], {after}));
      // the user can have it as in any other workbook
      wb.worksheets[0].getCell('B1').value = {formula: 'Macro1!A1', result: 3};
      const {B1} = cellsOf(await write(wb, PLAIN));
      return [B1, lostOf(wb).flatMap(({formulas}) => formulas)];
    };
    expect(await lostIn()).to.deep.equal(['<f>Macro1!A1</f><v>3</v>', []]);
    expect(await lostIn([X.formula(2, 0, macro, {result: 4})])).to.deep.equal(['<v>3</v>', ['Macro1!A1', 'Macro1!A1']]);
    expect((await lostIn([X.formula(2, 0, nameOf(3), {result: 4})]))[1]).to.deep.equal(['Macro1!A1', 'Uses']);
  });

  it('has the right number with another warning about formulas', async () => {
    const wb = await load(fileOf(ALL));
    // the formula in G1 can be about any of the two
    const sheet = wb.getWorksheet('Other');
    sheet.name = 'Old';
    wb.addWorksheet('Other');
    for (let i = 0; i < 2; i++) {
      await write(wb, PLAIN);
      expect(lostOf(wb).map(({count, cells = []}) => [count, cells.length]).sort()).to.deep.equal([[1, 0], [7, 7]]);
    }
  });

  it('is so for a call of a macro, with its name or its place', async () => {
    const one = cat(u8(0x1e), u16(1));
    const call = target => cat(target, one, u8(0x42, 2), u16(255));
    const records = [X.formula(0, 0, call(nameOf(1)), {result: 7}), X.formula(1, 0, call(macro), {result: 8})];
    const wb = await load(fileOf(records, {after: [name('Twice', macro)]}));
    const first = cellsOf(await write(wb));
    expect(first).to.deep.equal({A1: '<f>Twice(1)</f><v>7</v>', A2: '<f>Macro1!A1(1)</f><v>8</v>'});
    expect(cellsOf(await write(wb, PLAIN))).to.deep.equal({A1: '<v>7</v>', A2: '<v>8</v>'});
  });

  it('is so for a name that needs another name', async () => {
    const after = [name('Last', macro), name('Middle', cat(nameOf(1), u8(0x14))), name('Start', cat(nameOf(2), u8(0x14))), name('Good', other)];
    const records = [1, 2, 3, 4].map(number => X.formula(number - 1, 0, nameOf(number), {result: number}));
    const wb = await load(fileOf(records, {after}));
    await write(wb, PLAIN);
    expect(lostOf(wb)[0].formulas).to.deep.equal(['Last', 'Middle', 'Start']);
  });

  it('one without a value has a formula of its own, if that of the other cell is gone', async () => {
    const wb = await load(fileOf([X.formula(0, 0, macro, {result: 7})]));
    const [sheet] = wb.worksheets;
    sheet.getCell('A1').value = {formula: 'Macro1!A1', result: 7};
    sheet.getCell('A2').value = {sharedFormula: 'A1'};
    sheet.getCell('A3').value = {sharedFormula: 'A1', result: 9};
    const first = cellsOf(await write(wb));
    expect(cellsOf(await write(wb, PLAIN))).to.deep.equal({A1: '<v>7</v>', A2: '<f>Macro1!A2</f>', A3: '<v>9</v>'});
    expect(cellsOf(await write(wb))).to.deep.equal(first);
  });

  it('many names in many sheets', async () => {
    const after = Array.from({length: 5000}, (_, i) => name(`Run_${i}`, macro));
    const wb = await load(fileOf([X.formula(0, 0, nameOf(5000), {result: 7})], {after}));
    for (let i = 0; i < 300; i++) wb.addWorksheet(`More ${i}`).getCell('A1').value = i;
    const start = Date.now();
    await wb.xlsx.writeBuffer();
    expect(Date.now() - start).to.be.below(3000);
    expect(lostOf(wb)[0].formulas).to.deep.equal(['Run_4999']);
  });

  it('a workbook made from the model has them too', async () => {
    const wb = new ExcelJS.Workbook();
    wb.model = (await load(fileOf(ALL))).model;
    expect(cellsOf(await write(wb, PLAIN)).A1).to.equal('<v>7</v>');
    expect(lostOf(wb)[0].count).to.equal(7);
  });

  it('many of them', async () => {
    const records = Array.from({length: 30000}, (_, i) => X.formula(i, 0, macro, {result: i}));
    const wb = await load(fileOf(records));
    const start = Date.now();
    await wb.xlsx.writeBuffer();
    expect(Date.now() - start).to.be.below(5000);
    const [{count, cells, formulas}] = lostOf(wb);
    expect([count, cells.length, formulas.length]).to.deep.equal([30000, 100, 100]);
  });
});
