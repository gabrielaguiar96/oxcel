// The form controls of Excel 5.0 and 95. All about one is in its OBJ record, as the Developer's Kit of
// Office 97 says. No program that is at hand writes them, so here they are as records.
const X = require('./xls-file');
const {check} = require('./package');
const {load: open, write} = require('./kept');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;

const [BUTTON, CHECK, RADIO, EDIT, LABEL, FRAME, SPIN, SCROLL, LIST, BOX, DROP] = [7, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20];
const USUAL = 0x616;
const none = size => Buffer.alloc(size);
const even = bytes => (bytes.length % 2 ? cat(bytes, u8(0)) : bytes);
const letters = text => Buffer.from(text, 'latin1');

// a formula with its size before it
const sized = formula => cat(u16(formula.length), formula);
const formulaOf = tokens => (tokens.length ? even(cat(u16(tokens.length), u32(0), tokens)) : tokens);
// a cell and a range of the same sheet, and the first name
const cellOf = (row, col) => formulaOf(cat(u8(0x44), u16(row), u8(col)));
const rangeOf = (top, bottom, col) => formulaOf(cat(u8(0x25), u16(top, bottom), u8(col, col)));
const MACRO = formulaOf(cat(u8(0x43), u16(1), none(12)));

// `own` is what comes before the name, from the place 44 of the data on. `size` is that of the first macro
const object = (kind, id, own, more, {name = '', flags = USUAL, macro = u8(), row = id * 2, size = macro.length} = {}) => {
  const place = [1, 0, row, 0, 3, 0, row + 1, 0];
  const start = cat(u32(id), u16(kind, id, flags, ...place, size, 0, name.length, 0), u8(9, 8, 1, 1, 9, 0, 0, 1), u16(0), own);
  const named = name ? cat(start, u8(name.length), letters(name)) : start;
  return record(0x5d, even(named), more);
};
const runs = (count, font) => u16(0, font, 0, 0, count, 0, 0, 0);
// what has its text as a box has it
const worded = (kind, id, text, {textFlags = 0x212, font = 1, does = 0, letter = 0, macro = u8(), hasSize = kind === BUTTON, turn = 0, ...more} = {}) =>
  object(
    kind,
    id,
    cat(u16(text.length, 0, hasSize ? 16 : 0, 0, 0, textFlags, turn), none(6), u16(does, letter, 0)),
    cat(macro, even(letters(text)), runs(text.length, font)),
    {macro, ...more}
  );
const own = (size, textFlags = 0x200) => cat(none(10), u16(textFlags), none(size));
const checks = {
  [CHECK]: (id, text, [state, flags = 0, letter = 0], {link = u8(), macro = u8(), ...more} = {}) =>
    object(CHECK, id, own(20), cat(sized(macro), sized(link), u16(text.length), even(letters(text)), u16(state, letter, 0, flags)), more),
  [RADIO]: (id, text, [state, next, first], {link = u8(), macro = u8(), ...more} = {}) =>
    object(RADIO, id, own(32), cat(sized(macro), sized(link), u16(text.length), even(letters(text)), u16(state, 0, 0, 0, next, first)), more),
};
const edit = (id, text, numbers, {macro = u8(), ...more} = {}) =>
  object(EDIT, id, own(14), cat(sized(macro), u16(text.length), even(letters(text)), u16(...numbers)), more);
const groupBox = (id, text, [letter, flags], {macro = u8(), ...more} = {}) =>
  object(BOX, id, own(26), cat(sized(macro), u16(text.length), even(letters(text)), u16(letter, 0, flags)), more);
const moving = (kind, id, numbers, {link = u8(), macro = u8(), ...more} = {}) =>
  object(kind, id, cat(none(4), u16(...numbers)), cat(sized(macro), sized(link)), more);
const list = (id, numbers, [count, selected, flags, partner, ...marks], {link = u8(), range = u8(), macro = u8(), ...more} = {}) =>
  object(
    LIST,
    id,
    cat(none(4), u16(...numbers), none(18), u16(1), none(4)),
    cat(sized(macro), sized(link), sized(range), u16(count, selected, flags, partner), u8(...marks)),
    more
  );
const drop = (id, numbers, [count, selected, flags, style, lines, width], {link = u8(), range = u8(), macro = u8(), ...more} = {}) =>
  object(
    DROP,
    id,
    cat(none(4), u16(...numbers), none(18), u16(1), none(14), u16(0, 0, 9, 9), none(4)),
    cat(sized(macro), sized(link), sized(range), u16(count, selected, flags, 0, style, lines, width, 0)),
    more
  );

const font = (name, height) => record(0x31, u16(height, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, name.length), letters(name));
const globals = [
  font('Arial', 200),
  font('Courier', 240),
  record(0xe0, u16(0, 0, 1, 0x20), none(8)),
  record(0x18, u16(0x0c), u8(0, 5), u16(0, 0, 0), u8(0, 0, 0, 0), letters('Macro')),
];
const fileOf = sheets => X.container({Book: X.stream({version: 0x500, globals, sheets})});
// the name of the macro is in all the files, and the macro is not
const warningsOf = workbook =>
  workbook.warnings.map(({feature, count}) => [feature, count]).filter(([feature]) => feature !== 'definedNames');

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
// The controls of the only VML, by their type and the order in it
const save = async (records, sheets = []) => {
  const workbook = await load(fileOf([{name: 'Old', records}, ...sheets]));
  const file = await write(workbook);
  const vml = file.names.filter(one => /\.vml$/.test(one)).map(file.text).join('');
  const controls = vml
    .split('<v:shape ')
    .slice(1)
    .map(text => {
      const [, type, inside] = /<x:ClientData ObjectType="(\w+)">(.*?)<\/x:ClientData>/.exec(text);
      const values = {type};
      [...inside.matchAll(/<x:(\w+)(?:\/>|>([^<]*)<)/g)].forEach(([, name, value]) => (values[name] = value === undefined ? true : value));
      values.text = (/<font [^>]*>([^<]*)/.exec(text) || [])[1];
      values.font = (/<font face="(\w+)/.exec(text) || [])[1];
      values.filled = !/ filled="f"/.test(text);
      return values;
    });
  const properties = file.names.filter(one => /ctrlProp\d+\.xml$/.test(one)).map(file.text);
  return {workbook, file, vml, controls, properties, sheet: file.text('xl/worksheets/sheet1.xml')};
};

(engine && engine.name === 'rust' ? describe : describe.skip)('The form controls of Excel 5.0', () => {
  it('have their text, cell, list, macro and what they show', async () => {
    const {workbook, controls, sheet, properties} = await save([
      worded(BUTTON, 1, 'Go on', {macro: MACRO, name: 'Start'}),
      checks[CHECK](2, 'Yes', [1, 1], {link: cellOf(2, 5), name: 'Even'}),
      checks[RADIO](3, 'One', [1, 4, 1], {link: cellOf(3, 5)}),
      checks[RADIO](4, 'Two', [0, 3, 0]),
      worded(LABEL, 5, 'Words'),
      moving(SPIN, 6, [3, 1, 9, 2, 0, 0, 15, 0], {link: cellOf(4, 5), macro: MACRO}),
      moving(SCROLL, 7, [30, 0, 100, 1, 10, 1, 15, 8], {link: cellOf(5, 5)}),
      list(8, [0, 0, 2, 1, 5, 0, 15, 0], [3, 2, 0x10, 0, 0, 1, 1], {range: rangeOf(0, 2, 6), link: cellOf(6, 5)}),
      groupBox(9, 'Frame', [0, 1]),
      drop(10, [0, 0, 0, 1, 5, 0, 15, 0], [3, 1, 0, 0, 6, 50], {range: rangeOf(0, 2, 6), link: cellOf(7, 5), macro: MACRO}),
    ]);
    expect(warningsOf(workbook)).to.deep.equal([]);
    await check(await workbook.xlsx.writeBuffer());
    const [button, yes, one, two, label, spin, bar, items, frame, arrow] = controls;
    expect(button).to.include({type: 'Button', text: 'Go on', font: 'Courier', FmlaMacro: '[0]!Macro', filled: true});
    expect(button).to.include({Anchor: '1, 0, 2, 0, 3, 0, 3, 0'});
    expect(yes).to.include({type: 'Checkbox', text: 'Yes', Checked: '1', FmlaLink: '$F$3', NoThreeD: true, filled: false});
    expect(one).to.include({type: 'Radio', text: 'One', Checked: '1', FirstButton: true, FmlaLink: '$F$4'});
    expect(two).to.include({type: 'Radio', text: 'Two'}).and.to.not.have.any.keys('Checked', 'FirstButton');
    expect(label).to.include({type: 'Label', text: 'Words', font: 'Courier'});
    expect(spin).to.include({type: 'Spin', Val: '3', Min: '1', Max: '9', Inc: '2', FmlaLink: '$F$5', FmlaMacro: '[0]!Macro'});
    expect(bar).to.include({type: 'Scroll', Val: '30', Max: '100', Page: '10', Horiz: true, NoThreeD: true, FmlaLink: '$F$6'});
    expect(items).to.include({type: 'List', FmlaRange: '$G$1:$G$3', FmlaLink: '$F$7', Sel: '2', SelType: 'Multi', MultiSel: '2,3'});
    expect(frame).to.include({type: 'GBox', text: 'Frame', NoThreeD: true});
    expect(arrow).to.include({type: 'Drop', FmlaRange: '$G$1:$G$3', FmlaLink: '$F$8', Sel: '1', DropStyle: 'Combo', DropLines: '6', WidthMin: '50', FmlaMacro: '[0]!Macro'});
    // and where Excel 2010 and later look for them
    expect(properties).to.have.length(10);
    expect(sheet).to.include('name="Start"').and.to.include('name="Even"').and.to.include('name="Option Button 3"');
    const again = await write(await open(await workbook.xlsx.writeBuffer()));
    expect(again.names.filter(name => /ctrlProp\d/.test(name))).to.have.length(10);
  });

  it('are in a dialog too, with its frame and what its buttons and letters do', async () => {
    const records = [
      record(0x81, u16(0x4d1)),
      worded(FRAME, 1, 'Log in'),
      worded(LABEL, 2, 'Name:', {textFlags: 0}),
      edit(3, 'me', [1, 1, 1, 0]),
      checks[CHECK](4, 'Stay', [2, 0, 83]),
      groupBox(5, 'Kind', [75, 0]),
      worded(BUTTON, 6, 'OK', {does: 9, letter: 79}),
    ];
    const {workbook, controls, file} = await save([], [{name: 'Dialog1', records}]);
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(file.names).to.include('xl/dialogsheets/sheet1.xml');
    const [frame, label, field, stay, kind, ok] = controls;
    expect(frame).to.include({type: 'Dialog', text: 'Log in', font: 'Courier'});
    expect(label).to.include({type: 'Label', text: 'Name:', LockText: 'False'});
    expect(field).to.include({type: 'Edit', text: 'me', VTEdit: '1', MultiLine: true, VScroll: true});
    expect(stay).to.include({type: 'Checkbox', Checked: '2', Accel: '83'});
    expect(kind).to.include({type: 'GBox', Accel: '75'});
    expect(ok).to.include({type: 'Button', Default: true, Dismiss: true, Accel: '79'});
  });

  it('come out of their group, with a warning', async () => {
    const group = record(0x5d, cat(u32(1), u16(0, 1, USUAL, 1, 0, 1, 0, 3, 0, 9, 0, 0, 0, 0, 0), none(4), u16(9), none(16)));
    const {workbook, controls} = await save([group, checks[CHECK](2, 'In', [1]), checks[CHECK](9, 'Out', [0])]);
    expect(controls.map(({text}) => text)).to.deep.equal(['In', 'Out']);
    expect(controls[0].Anchor).to.equal('1, 0, 4, 0, 3, 0, 5, 0');
    expect(warningsOf(workbook)).to.deep.equal([['controlParts', 1]]);
  });

  it('give a warning if they are not whole', async () => {
    const whole = list(1, [0, 0, 2, 1, 5, 0, 15, 0], [3, 2, 0x10, 0, 0, 1, 1], {range: rangeOf(0, 2, 6)}).subarray(4);
    const featureOf = async records => warningsOf((await save(records)).workbook);
    for (let size = 34; size < whole.length; size += 5) {
      const [[feature, count] = []] = await featureOf([record(0x5d, whole.subarray(0, size))]); // eslint-disable-line no-await-in-loop
      expect([size < 88 ? 'formControls' : 'controlParts', 1], size).to.deep.equal([feature, count]);
    }
    // a cell and a macro that are not known, and a list that has a text field
    const bad = formulaOf(u8(0xff, 0));
    expect(await featureOf([checks[CHECK](1, 'x', [1], {link: bad})])).to.deep.equal([['controlParts', 1]]);
    expect(await featureOf([checks[CHECK](1, 'x', [1], {macro: bad})])).to.deep.equal([['controlParts', 1]]);
    expect(await featureOf([list(1, [0, 0, 0, 1, 1, 0, 1, 0], [0, 0, 4, 7])])).to.deep.equal([['controlParts', 1]]);
    // a dialog has one, and a sheet has not
    expect(await featureOf([worded(FRAME, 1, 'x')])).to.deep.equal([['formControls', 1]]);
  });
});
