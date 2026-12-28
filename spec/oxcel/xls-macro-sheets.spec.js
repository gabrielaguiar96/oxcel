// The sheets with macros of Excel 4.0 of an .xls, and that they are in the .xlsm that comes out.
//
// No program that is free writes them, so here they are as records.
const fs = require('fs');
const path = require('path');
const X = require('./xls-file');
const C = require('./chart-records');
const {check} = require('./package');
const {load: open, write} = require('./kept');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;

const MACRO = {kind: 1, bof: 0x40};
const styles = [X.font('Arial'), X.xf()];
const text = value => u8(0x17, value.length, 0, ...Buffer.from(value, 'latin1'));
const int = value => cat(u8(0x1e), u16(value));
// the bit of a command, and the one of its question
const command = (id, count, asks) => cat(u8(0x42, count | (asks ? 0x80 : 0)), u16(id | 0x8000));
const call = (id, count) => cat(u8(0x42, count), u16(id));
const ref = (row, col) => cat(u8(0x24), u16(row, col | 0xc000));
const ref3d = (sheet, row, col) => cat(u8(0x3a), u16(sheet, row, col));
const nameOf = number => cat(u8(0x23), u16(number, 0));
// a sheet of 0 is all of them
const name = (value, tokens, {flags = 0, sheet = 0, key = 0} = {}) =>
  record(
    0x18,
    u16(flags),
    u8(key, value.length),
    u16(tokens.length, 0, sheet),
    u8(0, 0, 0, 0),
    X.characters(value),
    tokens
  );
const builtIn = (id, tokens, sheet, flags = 0) =>
  record(0x18, u16(0x20 | flags), u8(0, 1), u16(tokens.length, 0, sheet), u8(0, 0, 0, 0, 0, id), tokens);
const area3d = (sheet, ...cells) => cat(u8(0x3b), u16(sheet, ...cells));

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const fileOf = (sheets, more = {}) => X.container({[more.version ? 'Book' : 'Workbook']: X.stream({globals: styles, sheets, ...more})});
const warningsOf = workbook =>
  workbook.warnings.map(({feature, worksheet, count}) => `${worksheet || ''} ${feature} ${count}`.trim()).sort();
const unescape = value =>
  value.replace(/&(lt|gt|quot|apos|amp);/g, (_, one) => ({lt: '<', gt: '>', quot: '"', apos: "'", amp: '&'}[one]));

// what the .xlsm has: the text of its workbook, and each sheet with macros
const save = async (sheets, more) => {
  const workbook = await load(fileOf(sheets, more));
  const file = await write(workbook);
  const macros = file.names.filter(one => /^xl\/macrosheets\/[^/]+\.xml$/.test(one)).map(one => {
    const xml = file.text(one);
    const cells = {};
    const tags = /<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>(.*?)<\/c>)/g;
    for (let found = tags.exec(xml); found; found = tags.exec(xml)) {
      const [, address, attributes, inside = ''] = found;
      const [, formula] = /<f>(.*?)<\/f>/.exec(inside) || [];
      const [, value] = /<v>(.*?)<\/v>/.exec(inside) || [];
      const [, type] = /\bt="(\w+)"/.exec(attributes) || [];
      cells[address] = {formula: formula && unescape(formula), value: value && unescape(value), type};
    }
    return {name: one, xml, cells, type: file.typeOf(one)};
  });
  return {workbook, file, macros, book: file.text('xl/workbook.xml')};
};
const formulasOf = ({cells}) => Object.keys(cells).map(address => cells[address].formula);
const column = list => list.map((tokens, row) => X.formula(row, 0, tokens));
const sheet = (records, more) => ({name: 'Macro1', records, ...MACRO, ...more});
const data = {name: 'Data', records: [X.number(0, 0, 5)]};

(engine && engine.name === 'rust' ? describe : describe.skip)('Sheets with macros of an .xls', () => {
  it('has the formulas, with commands, questions and the macros of the user', async () => {
    const {workbook, macros, book} = await save([
      data,
      sheet(
        column([
          cat(text('Hi <&>'), int(2), command(118, 2)),
          command(1, 0, true),
          cat(text('Data'), command(1, 1, true)),
          cat(int(1), ref(0, 0), call(185, 2)),
          cat(nameOf(1), int(7), call(255, 2)),
          call(55, 0),
        ])
      ),
    ], {after: [name('Mine', cat(u8(0x3a), u16(0, 0, 0)), {flags: 0x0a})], globals: [
      ...styles,
      record(0x1ae, u16(2, 0x401)),
      record(0x17, u16(1, 0, 1, 1)),
    ]});
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(macros).to.have.length(1);
    expect(macros[0].type).to.equal('application/vnd.ms-excel.macrosheet+xml');
    expect(formulasOf(macros[0])).to.deep.equal([
      'ALERT("Hi <&>",2)',
      'OPEN?()',
      'OPEN?("Data")',
      'GET.CELL(1,A1)',
      'Mine(7)',
      'RETURN()',
    ]);
    expect(book).to.match(/<sheet [^>]*name="Data"[^>]*\/><sheet [^>]*name="Macro1"/);
  });

  it('is not in an .xlsx, and is still there for the next .xlsm', async () => {
    const workbook = await load(fileOf([data, sheet([X.label(0, 0, 'one')])]));
    const plain = await check(await workbook.xlsx.writeBuffer());
    expect(plain.names.filter(one => /macrosheet/i.test(one))).to.deep.equal([]);
    expect(workbook.warnings.map(({feature}) => feature)).to.deep.equal(['sheets']);
    const again = await open(await workbook.xlsx.writeBuffer({macros: true}));
    const file = await write(again);
    expect(file.names).to.include('xl/macrosheets/sheet1.xml');
  });

  it('a formula with a command is not known in a worksheet', async () => {
    const workbook = await load(fileOf([{name: 'Data', records: column([command(1, 0)])}]));
    expect(workbook.worksheets[0].getCell('A1').value).to.equal(0);
    expect(warningsOf(workbook)).to.deep.equal(['Data formulas 1']);
  });

  it('has the values of the cells as they are', async () => {
    const result = cat(u8(0, 0, 0, 0, 0, 0), u16(0xffff));
    const long = Array.from({length: 1500}, (_, i) => X.label(i + 10, 1, `text ${i}`));
    const globals = [X.font('Arial'), X.xf(), X.xf({format: 14})];
    const {workbook, file, macros: [macro]} = await save([
      {name: 'Data', records: [X.label(0, 0, 'other')]},
      sheet([
        X.formula(0, 0, text('a'), {result}),
        record(0x207, X.text16('a <b> & c')),
        X.number(1, 0, 45000.5, 1),
        X.formula(2, 0, int(1), {result: 45000, style: 1}),
        ...long,
      ]),
    ], {globals});
    expect(warningsOf(workbook)).to.deep.equal([]);
    const {cells} = macro;
    expect(cells.A1).to.include({value: 'a <b> & c', type: 'str'});
    expect(cells.A2).to.include({value: '45000.5', type: undefined});
    expect(cells.A3).to.include({value: '45000', type: undefined});
    const shared = [...file.text('xl/sharedStrings.xml').matchAll(/<si><t[^>]*>(.*?)<\/t><\/si>/g)].map(([, one]) => one);
    const texts = Array.from({length: 1500}, (_, i) => shared[cells[`B${i + 11}`].value]);
    expect(texts).to.deep.equal(Array.from({length: 1500}, (_, i) => `text ${i}`));
  });

  it('has the state of the sheet, and one with the words of a country', async () => {
    const {macros, book} = await save([
      data,
      sheet([X.number(0, 0, 1)], {state: 2}),
      {...sheet([record(0x61), X.number(0, 0, 2)]), name: 'Other', state: 1},
    ]);
    expect(book).to.match(/<sheet (?=[^>]*name="Macro1")[^>]*state="veryHidden"/);
    expect(book).to.match(/<sheet (?=[^>]*name="Other")[^>]*state="hidden"/);
    expect(macros.map(({type}) => type)).to.deep.equal([
      'application/vnd.ms-excel.macrosheet+xml',
      'application/vnd.ms-excel.intlmacrosheet+xml',
    ]);
  });

  it('has the names of the macros, of the sheet, and of the same sheet', async () => {
    const globals = [
      ...styles,
      record(0x1ae, u16(2, 0x401)),
      record(0x1ae, u16(0), X.text16('\0')),
      record(0x17, u16(3, 0, 1, 1, 1, 0xfffe, 0xfffe, 0, 0, 0)),
    ];
    const after = [
      name('Run', ref3d(0, 0, 0), {flags: 0x0a | (14 << 6), key: 114}),
      name('Local', ref3d(0, 1, 0), {sheet: 2}),
      name('Here', ref3d(1, 2, 0)),
      name('_xlfn.IFERROR', cat(u8(0x1c, 0x1d)), {flags: 1}),
      builtIn(6, area3d(0, 0, 3, 0, 1), 2),
      builtIn(13, area3d(0, 0, 3, 0, 1), 2, 1),
    ];
    const {workbook, macros, book} = await save([data, sheet(column([ref3d(1, 4, 0), nameOf(2), nameOf(3)]))], {globals, after});
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(formulasOf(macros[0])).to.deep.equal(['!$A$5', 'Local', 'Here']);
    const names = [...book.matchAll(/<definedName ([^>]*)>([^<]*)</g)].map(([, attributes, value]) => {
      const all = {value};
      [...attributes.matchAll(/([\w:]+)="([^"]*)"/g)].forEach(([, key, one]) => (all[key] = one));
      return all;
    });
    expect(names).to.have.deep.members([
      {name: 'Run', function: '1', xlm: '1', functionGroupId: '14', shortcutKey: 'r', value: 'Macro1!$A$1'},
      {name: 'Local', localSheetId: '1', value: 'Macro1!$A$2'},
      {name: 'Here', value: '!$A$3'},
      {name: '_xlnm.Print_Area', localSheetId: '1', value: 'Macro1!$A$1:$B$4'},
      {name: '_xlnm._FilterDatabase', localSheetId: '1', hidden: '1', value: 'Macro1!$A$1:$B$4'},
    ]);
  });

  it('a name of a sheet that is not read is in the warnings, and not in the file', async () => {
    const globals = [...styles, record(0x1ae, u16(2, 0x401)), record(0x17, u16(1, 0, 1, 1))];
    const inside = cat(ref3d(0, 0, 0), int(1), int(0), call(78, 3));
    const after = [name('Gone', ref3d(0, 0, 0)), name('Inside', inside), name('Own', int(1), {sheet: 2}), name('Good', int(3))];
    const {workbook, book} = await save([data, {name: 'Module', records: [], kind: 6, bof: 6}], {globals, after});
    expect(warningsOf(workbook)).to.deep.equal(['definedNames 3', 'macroSheets 1']);
    expect([...book.matchAll(/<definedName name="(\w+)"/g)].map(([, one]) => one)).to.deep.equal(['Good']);
  });

  it('has its pictures, its background and its charts, and each picture is once in the file', async () => {
    const image = fs.readFileSync(path.join(__dirname, '../integration/data/image.png'));
    const png = {kind: 0xf01e, instance: 0x6e0, data: cat(Buffer.alloc(17), image)};
    const picture = {props: [[260, 1]], anchor: [3, 2, 0, 1, 0, 4, 0, 5, 0], object: X.object(8, 1)};
    const bitmap = cat(u32(12), u16(4, 4, 1, 24), Buffer.alloc(48, 7));
    const chart = C.shape(C.chart({groups: [C.group(0x1017, u16(0, 150, 0))]}));
    const {workbook, file, macros: [macro]} = await save([
      {name: 'Data', records: [X.drawing([picture])]},
      sheet([record(0xe9, u16(9, 1), u32(bitmap.length), bitmap), X.number(0, 0, 1), X.drawing([picture, chart])]),
    ], {globals: [...styles, X.pictures([png]), ...C.LINKS]});
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(macro.xml).to.match(/<drawing r:id="\w+"\/>.*<picture r:id="\w+"\/>/);
    expect(file.names.filter(one => /media/.test(one))).to.deep.equal(['xl/media/image1.png', 'xl/media/image2.bmp']);
    expect(file.names.filter(one => /charts\/chart/.test(one))).to.have.length(1);
  });

  it('of Excel 5.0', async () => {
    const own = record(0x17, u8(0, 0));
    const same = cat(u8(0x5a), u16(1), Buffer.alloc(8), u16(0, 0, 4), u8(0));
    const {macros: [macro], workbook} = await save([
      {name: 'Data', records: []},
      sheet([X.formula(0, 0, cat(u8(0x17, 2, 72, 105), command(118, 1))), X.formula(1, 0, same)]),
    ], {version: 0x500, globals: [record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, 5), Buffer.from('Arial')), record(0xe0, u16(0, 0, 1, 0x20), u32(0, 0)), record(0x16, u16(1)), own]});
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(formulasOf(macro)).to.deep.equal(['ALERT("Hi")', '!$A$5']);
  });

  it('has a note, a button and the page', async () => {
    const box = {
      type: 202,
      id: 1025,
      anchor: [3, 2, 0, 1, 0, 4, 0, 5, 0],
      object: X.object(25, 7, {more: [u16(13, 22), Buffer.alloc(22)]}),
      text: X.boxText('look'),
    };
    const button = {type: 201, id: 1026, anchor: [3, 5, 0, 1, 0, 7, 0, 3, 0], props: [[896, Buffer.from('My button\0', 'utf16le')]], object: X.object(7, 8), text: X.boxText('Press')};
    const numbers = cat(u16(0x0c, 20), u8(0, 0, 0, 0), u16(7, 1, 90, 2, 10, 0, 16, 0));
    const bar = {type: 201, id: 1027, anchor: [3, 5, 0, 5, 0, 7, 0, 9, 0], object: X.object(17, 9, {more: [numbers]})};
    const {workbook, file, macros: [macro]} = await save([
      data,
      sheet([
        record(0x14, X.text16('&CMacros')),
        X.number(0, 0, 1),
        X.drawing([box, button, bar]),
        record(0x1c, u16(1, 1, 0, 7), X.text16('Ana'), u8(0)),
      ]),
    ]);
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(macro.xml).to.include('<oddHeader>&amp;CMacros</oddHeader>');
    expect(macro.xml).to.match(/<legacyDrawing r:id="\w+"\/>/);
    const comments = file.names.filter(one => /comments\d*\.xml$/.test(one));
    expect(comments).to.have.length(1);
    expect(file.text(comments[0])).to.include('look');
    const vml = file.names.filter(one => /\.vml$/.test(one)).map(file.text).join('');
    expect(vml).to.include('ObjectType="Note"').and.to.include('ObjectType="Button"').and.to.include('Press');
    expect(vml).to.include('<x:Val>7</x:Val><x:Min>1</x:Min><x:Max>90</x:Max><x:Inc>2</x:Inc><x:Page>10</x:Page>');
    // the other places that a control has in a worksheet are not for such a sheet
    expect(macro.xml).to.not.include('<control');
    expect(macro.xml).to.not.include('<drawing');
    expect(vml).to.match(/<v:shape id="My_x0020_button" o:spid="_x0000_s\d+"/);
    expect(file.names.filter(one => /ctrlProp/.test(one))).to.deep.equal([]);
  });

  it('has what Windows says about its printer, and so do a dialog and a worksheet', async () => {
    const pages = ['Data', 'Macro1', 'Dialog1'].map(about => {
      const bytes = Buffer.alloc(220);
      bytes.write(about, 'utf16le');
      u16(0x401, 0, 220, 0).copy(bytes, 64);
      return bytes;
    });
    const printed = i => [
      record(0x4d, u16(0), pages[i]),
      record(0xa1, u16(9, 100, 1, 1, 1, 2, 600, 600), X.f64(0.5), X.f64(0.5), u16(1)),
    ];
    const dialog = {name: 'Dialog1', records: [record(0x81, u16(0x4d1)), ...printed(2)]};
    const {workbook, file} = await save([{...data, records: [...printed(0), ...data.records]}, sheet([...printed(1), X.number(0, 0, 1)]), dialog]);
    expect(warningsOf(workbook)).to.deep.equal([]);
    const printers = file.sheets.map(({part}) => {
      const [, id] = /<pageSetup [^>]*r:id="(\w+)"/.exec(file.text(part)) || [];
      const rels = file.text(part.replace(/[^/]*$/, '_rels/$&.rels')).match(/<Relationship [^>]*>/g);
      const [, target] = /Target="[^"]*\/([^"/]*)"/.exec(rels.find(rel => rel.includes(`"${id}"`)));
      return file.parts[`xl/printerSettings/${target}`].equals(pages[file.sheets.findIndex(one => one.part === part)]);
    });
    expect(printers).to.deep.equal([true, true, true]);
  });

  it('with a name that Excel does not take has another one, and the formulas and names follow', async () => {
    const after = [record(0x1ae, u16(2, 0x401)), record(0x17, u16(2, 0, 0, 0, 0, 1, 1)), name('Start', ref3d(1, 0, 0), {flags: 8 | 2})];
    const {workbook, macros: [macro], book} = await save([data, sheet([X.formula(0, 0, ref3d(1, 4, 0))], {name: 'My:macros'})], {after});
    expect(warningsOf(workbook)).to.deep.equal(['My_macros renamedSheets 1']);
    expect(formulasOf(macro)).to.deep.equal(['My_macros!$A$5']);
    expect(book).to.include('name="My_macros"').and.to.include('>&apos;My_macros&apos;!$A$1</definedName>');
  });

  it('what such a sheet has no place for in an .xlsx is in the warnings', async () => {
    const {workbook, macros: [macro]} = await save([
      data,
      sheet([X.number(0, 0, 1), record(0xe5, u16(1, 0, 0, 0, 1))]),
    ]);
    expect(warningsOf(workbook)).to.deep.equal(['Macro1 macroSheetParts 1']);
    expect(macro.xml).to.not.include('mergeCell');
    expect(macro.cells.A1.value).to.equal('1');
  });

  it('a file with only such a sheet', async () => {
    const workbook = await load(fileOf([sheet([X.label(0, 0, 'alone')])]));
    expect(workbook.worksheets).to.deep.equal([]);
    expect(warningsOf(workbook)).to.deep.equal([]);
    const file = await write(workbook);
    expect(file.names).to.include('xl/macrosheets/sheet1.xml');
    expect(file.text('xl/workbook.xml')).to.match(/<sheets><sheet [^>]*name="Macro1"[^>]*\/><\/sheets>/);
    // a list of titles cannot be empty
    expect(file.text('docProps/app.xml')).to.not.include('vt:vector');
    // an .xlsx has nothing of it
    await workbook.xlsx.writeBuffer();
    expect(warningsOf(workbook)).to.deep.equal(['sheets 1']);
  });

  it('a sheet that is cut is an error', async () => {
    const cut = record(0x203, u16(0, 0, 0), u8(0, 0));
    let error;
    await load(fileOf([data, sheet([cut])])).catch(one => (error = one));
    expect(error, 'an error').to.be.an('error');
    expect(error.message).to.match(/damaged or incomplete/);
  });

  it('many sheets', async () => {
    const list = Array.from({length: 40}, (_, i) => ({...sheet([X.label(0, 0, `t${i}`)]), name: `M${i}`}));
    const {file, macros} = await save([data, ...list]);
    expect(macros).to.have.length(40);
    const shared = [...file.text('xl/sharedStrings.xml').matchAll(/<t[^>]*>(.*?)<\/t>/g)].map(([, one]) => one);
    const order = [...file.text('xl/workbook.xml').matchAll(/<sheet [^>]*name="(M\d+)"/g)].map(([, one]) => one);
    expect(order).to.deep.equal(list.map(one => one.name));
    expect(macros.map(({cells}) => shared[cells.A1.value])).to.have.members(list.map((_, i) => `t${i}`));
  });
});
