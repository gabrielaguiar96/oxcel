// The dialogs of Excel 5.0 and 95 that an .xls of Excel 97 or later still has, and that they are in the
// .xlsm that comes out.
//
// No program that is free writes them, so here they are as records.
const X = require('./xls-file');
const {check} = require('./package');
const {load: open, write} = require('./kept');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, cat, record} = X;

const styles = [X.font('Tahoma'), X.xf()];
const OPTIONS = record(0x81, u16(0x4d1));
const part = (kind, ...data) => {
  const bytes = cat(...data);
  return cat(u16(kind, bytes.length), bytes);
};
// a text has what a button does and the letter of a control at its third number
const textOf = (value, {does = 0, letter = '', flags = 0x212} = {}) => {
  const bytes = X.boxText(value, undefined, flags);
  u16(does, letter ? letter.charCodeAt(0) : 0).copy(bytes, 8);
  return bytes;
};
const controlOf = (kind, id, row, {more, text} = {}) => ({
  type: 201,
  anchor: [3, 1, 0, row, 0, 4, 0, row + 2, 0],
  object: X.object(kind, id, {more}),
  text,
});

const dialog = [
  OPTIONS,
  X.drawing([
    controlOf(15, 1, 0, {text: textOf('Log in')}),
    controlOf(14, 2, 2, {text: textOf('Name:', {letter: 'N'})}),
    controlOf(13, 3, 4, {more: [part(0x10, u16(1, 0, 0, 0))], text: textOf('', {flags: 0x8212}).subarray(0, 22)}),
    controlOf(11, 4, 6, {more: [part(0x0a, u16(1, 0, 0, 0, 0, 0)), part(0x12, u16(1, 83, 0, 0))], text: textOf('Stay', {letter: 'S'})}),
    controlOf(7, 5, 8, {text: textOf('OK', {does: 9, letter: 'O'})}),
    controlOf(7, 6, 10, {text: textOf('Cancel', {does: 4})}),
    controlOf(7, 7, 12, {text: textOf('Help', {does: 2})}),
  ]),
];

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const fileOf = (records, {sheets = [{name: 'Data', records: [X.number(0, 0, 5)]}], ...more} = {}) =>
  X.container({Workbook: X.stream({globals: styles, sheets: [...sheets, {name: 'Dialog1', records, ...more}]})});
const warningsOf = workbook =>
  workbook.warnings.map(({feature, worksheet, count}) => `${worksheet || ''} ${feature} ${count}`.trim()).sort();
const save = async (records, more) => {
  const workbook = await load(fileOf(records, more));
  const file = await write(workbook);
  const vml = file.names.filter(one => /\.vml$/.test(one)).map(file.text).join('');
  const controls = [...vml.matchAll(/<x:ClientData ObjectType="(\w+)">(.*?)<\/x:ClientData>/g)].map(([, type, inside]) => {
    const values = {type};
    [...inside.matchAll(/<x:(\w+)(?:\/>|>([^<]*)<)/g)].forEach(([, name, value]) => (values[name] = value === undefined ? true : value));
    return values;
  });
  return {workbook, file, vml, controls, xml: file.text(file.names.find(one => /^xl\/dialogsheets\/\w+\.xml$/.test(one)))};
};

(engine && engine.name === 'rust' ? describe : describe.skip)('Dialog sheets of an .xls', () => {
  it('have their frame, and what their buttons and letters do', async () => {
    const {workbook, file, vml, controls, xml} = await save(dialog);
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(['Data']);
    expect(file.typeOf('xl/dialogsheets/sheet1.xml')).to.match(/spreadsheetml\.dialogsheet\+xml$/);
    expect(file.text('xl/workbook.xml')).to.match(/name="Data"[^>]*\/><sheet [^>]*name="Dialog1"/);
    expect(xml).to.match(/<dialogsheet .*<\/dialogsheet>$/).and.to.not.match(/<(dimension|cols|sheetData)\b/);
    expect(controls.map(({type}) => type)).to.deep.equal(['Dialog', 'Label', 'Edit', 'Checkbox', 'Button', 'Button', 'Button']);
    const [frame, label, edit, check1, ok, cancel, help] = controls;
    expect(frame).to.not.have.any.keys('Default', 'Cancel', 'Dismiss', 'Help', 'Accel');
    expect(label).to.include({Accel: '78'});
    expect(edit).to.include({VTEdit: '1', SecretEdit: true});
    expect(check1).to.include({Checked: '1', Accel: '83'});
    expect(ok).to.include({Default: true, Dismiss: true, Accel: '79'}).and.to.not.have.any.keys('Cancel', 'Help');
    expect(cancel).to.include({Cancel: true}).and.to.not.have.any.keys('Default', 'Dismiss', 'Accel');
    expect(help).to.include({Help: true});
    expect(vml).to.include('Log in').and.to.include('Stay');
    // the other places that a control has in a worksheet are not for such a sheet
    expect(xml).to.not.match(/<(control|drawing)\b/);
    expect(file.names.filter(one => /ctrlProp|drawing\d+\.xml/.test(one))).to.deep.equal([]);
  });

  it('have their size, that comes from the cells that they do not have', async () => {
    const {xml, vml, workbook} = await save([record(0x55, u16(3)), record(0x225, u16(0, 160)), ...dialog]);
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(xml).to.match(/<sheetFormatPr [^>]*defaultRowHeight="8"/).and.to.match(/<sheetFormatPr [^>]*defaultColWidth="4\.5\d+"/);
    const [, height] = /height:([\d.]+)pt/.exec(vml);
    expect(Number(height)).to.equal(16);
    const [, width] = /width:([\d.]+)pt/.exec(vml);
    // three columns of 32 pixels: three characters and what is around them
    expect(Number(width)).to.equal(72);
    expect(vml).to.include('<x:Anchor>1, 0, 0, 0, 4, 0, 2, 0</x:Anchor>');
  });

  it('are the only ones with letters and buttons that close', async () => {
    const {controls, workbook} = await save([OPTIONS], {sheets: [{name: 'Data', records: dialog.slice(1)}]});
    expect(warningsOf(workbook)).to.deep.equal(['Data formControls 1']);
    expect(controls).to.have.length(6);
    controls.forEach(one => expect(one).to.not.have.any.keys('Default', 'Cancel', 'Dismiss', 'Help', 'Accel'));
  });

  it('alone in a file', async () => {
    const {workbook, file} = await save(dialog, {sheets: []});
    expect(workbook.worksheets).to.deep.equal([]);
    expect(file.text('xl/workbook.xml')).to.match(/<sheets><sheet [^>]*name="Dialog1"[^>]*\/><\/sheets>/);
    await workbook.xlsx.writeBuffer();
    expect(warningsOf(workbook)).to.deep.equal(['sheets 1']);
  });

  it('are not in an .xlsx, and are still there in the next .xlsm', async () => {
    const workbook = await load(fileOf(dialog, {state: 1}));
    const plain = await check(await workbook.xlsx.writeBuffer());
    expect(plain.names.filter(one => /dialog|ctrlProp|vml/i.test(one))).to.deep.equal([]);
    expect(warningsOf(workbook)).to.deep.equal(['sheets 1']);
    const file = await write(await open(await workbook.xlsx.writeBuffer({macros: true})));
    expect(file.names).to.include('xl/dialogsheets/sheet1.xml');
    expect(file.text('xl/workbook.xml')).to.match(/<sheet (?=[^>]*name="Dialog1")[^>]*state="hidden"/);
  });

  it('with macros of Excel 4.0 in the same file', async () => {
    const macro = {name: 'Macro1', kind: 1, bof: 0x40, records: [X.label(0, 0, 'one')]};
    const {file, workbook} = await save(dialog, {sheets: [macro, {name: 'Data', records: []}]});
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(file.names.filter(one => /xl\/\w+sheets\/\w+\.xml$/.test(one)).map(one => one.replace(/\d+/, '')).sort()).to.deep.equal([
      'xl/dialogsheets/sheet.xml',
      'xl/macrosheets/sheet.xml',
      'xl/worksheets/sheet.xml',
    ]);
    expect([...file.text('xl/workbook.xml').matchAll(/<sheet [^>]*?name="(\w+)"/g)].map(([, one]) => one)).to.deep.equal(['Macro1', 'Data', 'Dialog1']);
  });

  it('say what Excel has not in them', async () => {
    const {workbook, xml} = await save([OPTIONS, X.number(0, 0, 1), X.number(1, 0, 1), record(0xe5, u16(1, 0, 0, 0, 1))]);
    expect(warningsOf(workbook)).to.deep.equal(['Dialog1 dialogSheetParts 3']);
    expect(xml).to.not.include('<c ');
  });

  it('a frame is only in a dialog, and a text field with a list says that they are apart', async () => {
    const {workbook} = await save([
      OPTIONS,
      X.drawing([controlOf(13, 1, 0, {more: [part(0x10, u16(0, 0, 0, 2))]}), controlOf(18, 2, 4, {more: [part(0x13, u16(0, 0, 0, 4, 1))]})]),
    ], {sheets: [{name: 'Data', records: [X.drawing([controlOf(15, 1, 0)])]}]});
    expect(warningsOf(workbook)).to.deep.equal(['Data formControls 1', 'Dialog1 controlParts 2']);
  });

  it('are in the list of the sheets, by what they are', async () => {
    const {sheetsOf} = verquire('xls');
    const list = async records => (await sheetsOf(fileOf(records))).sheets.map(({name, kind}) => [name, kind]);
    expect(await list(dialog)).to.deep.equal([['Data', 0], ['Dialog1', 3]]);
    // before the others, it does not take their number
    const data = {name: 'Data', records: [X.number(0, 0, 5)]};
    const bytes = X.container({Workbook: X.stream({globals: styles, sheets: [{name: 'Dialog1', records: dialog}, data]})});
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes);
    const [{id}] = workbook.worksheets;
    const listed = await ExcelJS.listSheets(bytes);
    expect(listed.sheets.map(one => [one.id, one.name, one.type])).to.deep.equal([[2, 'Dialog1', 'dialogsheet'], [id, 'Data', 'worksheet']]);
    for (const options of [{}, {sheets: ['Data']}]) {
      const found = [];
      // eslint-disable-next-line no-await-in-loop
      for await (const {sheet, rows} of ExcelJS.readRows(bytes, options)) found.push([sheet.id, sheet.name, rows[0].values[1]]);
      expect(found, JSON.stringify(options)).to.deep.equal([[id, 'Data', 5]]);
    }
    expect(await list([])).to.deep.equal([['Data', 0], ['Dialog1', 0]]);
    expect(await list([record(0x81, u8(1))])).to.deep.equal([['Data', 0], ['Dialog1', 0]]);
  });
});
