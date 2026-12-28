// The ranges that a sheet of an .xls consolidates, and who changes a range without its password.
// LibreOffice writes none of them. The bytes about the users are those of a file of Excel, with other numbers
const JSZip = require('jszip');
const X = require('./xls-file');
const C = require('./chart-records');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const partsOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const text = async name => (zip.file(name) ? zip.file(name).async('string') : '');
  return {xml: await text('xl/worksheets/sheet1.xml'), rels: await text('xl/worksheets/_rels/sheet1.xml.rels')};
};
const CELL = X.number(0, 0, 1);
const fileOf = (records, {more = [], ...others} = {}) =>
  X.container({
    [others.version ? 'Book' : 'Workbook']: X.stream({
      ...others,
      sheets: [{name: 'Sheet1', records: [CELL, ...records]}, {name: 'My & data', records: []}, ...more],
    }),
  });
// what is in the new file, and in the one after it
const save = async (bytes, change = () => {}) => {
  const workbook = await load(bytes);
  change(workbook);
  const parts = await partsOf(workbook);
  const again = await load(await workbook.xlsx.writeBuffer());
  expect(again.warnings).to.deep.equal([]);
  return {lost: workbook.warnings.map(({feature, count}) => [feature, count]), workbook, all: [parts, await partsOf(again)]};
};
const consolidationIn = ({xml}) => (/<dataConsolidate\b.*?(?:\/>|<\/dataConsolidate>)/.exec(xml.replace(/(<dataConsolidate\b[^>]*[^/])>/, '$1 >')) || [])[0];
const targetsOf = ({xml, rels}) =>
  Array.from(xml.matchAll(/<dataRef [^>]*r:id="([^"]*)"/g), ([, id]) => new RegExp(`<Relationship Id="${id}" [^>]*Target="([^"]*)" TargetMode="External"`).exec(rels)[1]);
const refsOf = ({xml}) => Array.from(xml.matchAll(/<dataRef ([^>]*)\/>/g), ([, text]) => text.replace(/ r:id="[^"]*"/, ' r:id'));

const how = (...words) => record(0x50, u16(...words));
const range = (top, bottom, left, right, file) => record(0x51, u16(top, bottom), u8(left, right), X.text16(file), u8(0));
const named = (name, file) => record(0x52, X.text16(name), ...(file ? [X.text16(file), u8(0)] : [u16(0)]));
const builtIn = (id, file) => record(0x1b5, u8(id, 0, 0, 0), ...(file ? [X.text16(file), u8(0)] : [u16(0)]));

(engine && engine.name === 'rust' ? describe : describe.skip)('what a sheet of an .xls consolidates', () => {
  it('has its function, its labels and its ranges, of this workbook and of others', async () => {
    const records = [
      how(0, 1, 1, 1),
      range(0, 4, 0, 2, '\u0002My & data'),
      range(3, 3, 1, 1, '\u0002sheet1'),
      range(0, 65535, 1, 2, '\u0002Sheet1'),
      range(0, 16383, 1, 2, '\u0002Sheet1'),
      range(0, 9, 0, 1, '\u0001\u0001CFiles\u0003[Sales 1.xls]North'),
      named('Totals'),
      named('Own', '\u0002Sheet1'),
      named('Theirs', '\u0001[Sales 2.xls]'),
      builtIn(6, '\u0002Sheet1'),
    ];
    const {lost, all} = await save(fileOf(records));
    expect(lost).to.deep.equal([]);
    for (const parts of all) {
      expect(consolidationIn(parts)).to.match(/^<dataConsolidate[^>]* function="average" leftLabels="1" topLabels="1" link="1" ?><dataRefs count="9">/);
      expect(refsOf(parts)).to.deep.equal([
        'ref="A1:C5" sheet="My &amp; data"',
        'ref="B4" sheet="Sheet1"',
        'ref="B:C" sheet="Sheet1"',
        'ref="B1:C16384" sheet="Sheet1"',
        'ref="A1:B10" sheet="North" r:id',
        'name="Totals"',
        'name="Own" sheet="Sheet1"',
        'name="Theirs" r:id',
        'name="_xlnm.Print_Area" sheet="Sheet1"',
      ]);
      expect(targetsOf(parts)).to.deep.equal(['file:///C:\\Files\\Sales%201.xls', 'Sales%202.xls']);
    }
  });

  it('knows all the functions', async () => {
    const names = [];
    for (let kind = 0; kind <= 10; kind++) {
      const {lost, all} = await save(fileOf([how(kind, 0, 0, 0)]));
      expect(lost).to.deep.equal([]);
      names.push((/<dataConsolidate function="(\w+)"\/>/.exec(all[0].xml) || [])[1]);
    }
    expect(names).to.deep.equal(['average', 'countNums', 'count', 'max', 'min', 'product', 'stdDev', 'stdDevp', undefined, 'var', 'varp']);
    expect((await save(fileOf([how(8, 0, 0, 0)]))).all[1].xml).to.contain('<dataConsolidate/>');
    const {lost, all} = await save(fileOf([how(11, 0, 1, 0)]));
    expect(lost).to.deep.equal([['consolidation', 1]]);
    expect(all[0].xml).to.contain('<dataConsolidate topLabels="1"/>');
  });

  it('follows the sheets and their rows, but not those of other workbooks', async () => {
    const records = [how(8, 0, 0, 0), range(4, 8, 0, 1, '\u0002Sheet1'), range(4, 8, 0, 1, '\u0001[Other.xls]Sheet1')];
    records.push(range(0, 65535, 1, 2, '\u0002Sheet1'));
    const {all} = await save(fileOf(records), ({worksheets: [sheet]}) => {
      sheet.spliceRows(1, 0, []);
      sheet.spliceColumns(1, 0, []);
      sheet.name = 'New';
    });
    for (const parts of all) expect(refsOf(parts)).to.deep.equal(['ref="B6:C10" sheet="New"', 'ref="A5:B9" sheet="Sheet1" r:id', 'ref="C:D" sheet="New"']);
  });

  it('has the new names of a sheet and of a name that Excel cannot have', async () => {
    const tokens = cat(u8(0x3b), u16(0, 0, 3, 0, 2));
    const name = record(0x18, u16(0), u8(0, 7), u16(tokens.length, 0, 0), u8(0, 0, 0, 0), X.characters('TAX2010'), tokens);
    const after = [record(0x1ae, u16(3, 0x401)), record(0x17, u16(1, 0, 0, 0)), name];
    const records = [how(8, 0, 0, 0), range(0, 4, 0, 2, '\u0002a[1]'), named('Tax2010')];
    const {lost, all, workbook} = await save(fileOf(records, {after, more: [{name: 'A[1]', records: []}]}));
    const now = workbook.worksheets[2].name;
    expect(now).not.to.equal('A[1]');
    expect(lost.map(([feature]) => feature)).not.to.include('consolidation');
    for (const parts of all) expect(refsOf(parts)).to.deep.equal([`ref="A1:C5" sheet="${now}"`, 'name="_TAX2010"']);
  });

  it('is there in Excel 5.0', async () => {
    const short = text => cat(u8(text.length), Buffer.from(text, 'latin1'));
    const records = [
      how(4, 0, 1, 0),
      record(0x51, u16(0, 16383), u8(0, 2), short('\u0003Sheet1')),
      record(0x51, u16(0, 4), u8(0, 2), short('\u0002My & data')),
      record(0x52, short('Totals'), short('')),
      record(0x1b5, u8(4, 0, 0, 0), short('\u0002Sheet1')),
    ];
    const {lost, all} = await save(fileOf(records, {version: 0x500, globals: []}));
    expect(lost).to.deep.equal([]);
    expect(refsOf(all[1])).to.deep.equal(['ref="A:C" sheet="Sheet1"', 'ref="A1:C5" sheet="My &amp; data"', 'name="Totals"', 'name="_xlnm.Database" sheet="Sheet1"']);
    expect(consolidationIn(all[1])).to.contain('function="min" topLabels="1"');
  });

  it('says what it does not know, and reads the rest', async () => {
    const records = [
      how(8, 0, 0, 0),
      range(0, 4, 0, 2, '\u0002Gone'),
      range(0, 4, 0, 2, ''),
      record(0x51, u8(1, 2, 3)),
      record(0x52, u16(9), u8(0)),
      range(0, 1, 0, 1, '\u0002Sheet1'),
    ];
    const {lost, all} = await save(fileOf(records));
    expect(lost).to.deep.equal([['consolidation', 4]]);
    expect(refsOf(all[1])).to.deep.equal(['ref="A1:B2" sheet="Sheet1"']);
    // the first record is too short
    expect((await save(fileOf([how(8, 1, 0)]))).lost).to.deep.equal([['consolidation', 1]]);
    // a workbook that is nowhere, and a range without the first record
    const other = await save(fileOf([how(8, 0, 0, 0), range(0, 4, 0, 2, '\u0001\u0010[Other.xls]A')]));
    expect(other.lost).to.deep.equal([['externalPlaces', 1]]);
    const alone = await save(fileOf([range(0, 1, 0, 1, '\u0002Sheet1')]));
    expect(alone.lost).to.deep.equal([['consolidation', 1]]);
    expect(alone.all[0].xml).to.not.contain('dataConsolidate');
  });

  it('is not there with ignoreNodes, and a chart in its own sheet does not have one', async () => {
    const workbook = await load(fileOf([how(8, 1, 0, 0), range(0, 1, 0, 1, '\u0001[A.xls]B')]), {ignoreNodes: ['dataConsolidate']});
    const {xml, rels} = await partsOf(workbook);
    expect(xml).to.not.contain('dataConsolidate');
    expect(rels).to.not.contain('A.xls');
    const more = [{name: 'Chart', kind: 2, bof: 0x20, records: [...C.chart({groups: [C.group(0x1017, u16(0, 150, 0))]}), how(8, 0, 0, 0)]}];
    expect((await save(fileOf([], {more}))).lost.filter(([feature]) => feature !== 'chartParts')).to.deep.equal([]);
  });
});

(engine && engine.name === 'rust' ? describe : describe.skip)('who changes a range of an .xls without its password', () => {
  const user = (authority, ...parts) => cat(u8(1, parts.length, 0, 0, 0, 0, 0, authority), u32(...parts));
  const EVERYONE = user(1, 0);
  const PERSON = user(5, 21, 1000000001, 2000000002, 3000000003, 1003);
  const allow = (who, {kind = 0, flags = 0, rights = 1} = {}) => cat(u8(kind, flags), u16(8 + who.length), u32(rights), who);
  const listOf = (...entries) => {
    const all = cat(...entries);
    return cat(u8(2, 0), u16(8 + all.length, entries.length, 0), all);
  };
  const security = ({control = 0x8004, owner = EVERYONE, group = EVERYONE, sacl, dacl = listOf(allow(PERSON))} = {}) => {
    let at = 20;
    const parts = [owner, group, sacl, dacl];
    const places = parts.map(part => {
      const place = part ? at : 0;
      at += part ? part.length : 0;
      return place;
    });
    return cat(u8(1, 0), u16(control), u32(...places), ...parts.filter(Boolean));
  };
  const protectedRange = (users, {size = users && users.length, password = 0} = {}) =>
    record(0x868, u16(0x868, 0, 0, 0, 0, 0, 2), u8(1), u32(0), u16(1), u32(0), u16(0), u16(1, 3, 0, 1), u32(users ? 1 : 0, password), X.text16('Mine'), ...(users ? [u32(size), users] : []));
  const rangeIn = ({xml}) => /<protectedRange [^>]*>/.exec(xml)[0];
  const textOf = parts => (/ securityDescriptor="([^"]*)"/.exec(rangeIn(parts)) || [])[1];

  it('is a list in the text that Excel writes', async () => {
    const {lost, all} = await save(fileOf([protectedRange(security(), {password: 0xcc40})]));
    expect(lost).to.deep.equal([]);
    for (const parts of all) {
      expect(rangeIn(parts)).to.equal(
        '<protectedRange password="CC40" sqref="A2:B4" name="Mine" securityDescriptor="O:WDG:WDD:(A;;CC;;;S-1-5-21-1000000001-2000000002-3000000003-1003)"/>'
      );
    }
  });

  it('knows more than Excel writes', async () => {
    const cases = [
      [{dacl: listOf(allow(PERSON, {kind: 1}), allow(user(5, 11)))}, 'O:WDG:WDD:(D;;CC;;;S-1-5-21-1000000001-2000000002-3000000003-1003)(A;;CC;;;AU)'],
      [{owner: user(5, 32, 544), group: user(5, 18), control: 0x9504}, 'O:BAG:SYD:PARAI(A;;CC;;;S-1-5-21-1000000001-2000000002-3000000003-1003)'],
      [{owner: null, group: null, dacl: listOf(allow(EVERYONE, {flags: 0x13, rights: 0x10000003}))}, 'D:(A;OICIID;GACCDC;;;WD)'],
      [{dacl: listOf(allow(EVERYONE, {rights: 0x200001}))}, 'O:WDG:WDD:(A;;0x200001;;;WD)'],
      [{dacl: listOf()}, 'O:WDG:WDD:'],
      [{dacl: null}, 'O:WDG:WDD:NO_ACCESS_CONTROL'],
      [{control: 0x8014, sacl: listOf(allow(EVERYONE, {kind: 2, flags: 0xc0}))}, 'O:WDG:WDD:(A;;CC;;;S-1-5-21-1000000001-2000000002-3000000003-1003)S:(AU;SAFA;CC;;;WD)'],
    ];
    for (const [given, text] of cases) {
      const {lost, all} = await save(fileOf([protectedRange(security(given))]));
      expect(lost).to.deep.equal([]);
      expect(textOf(all[1])).to.equal(text);
    }
  });

  it('is a warning if it is damaged, and the range is there', async () => {
    const whole = security();
    const bad = [
      whole.subarray(0, 60),
      whole.subarray(0, 10),
      cat(u8(2), whole.subarray(1)),
      security({control: 4}),
      // the numbers of the first user would be those of the second one
      security({dacl: listOf(allow(cat(u8(1, 3), PERSON.subarray(2, 12))), allow(PERSON))}),
      security({dacl: listOf(allow(PERSON, {kind: 5}))}),
      security({dacl: listOf(allow(PERSON, {flags: 0x20}))}),
      security({dacl: cat(u8(2, 0), u16(8, 0xffff, 0))}),
      security({owner: u8(1, 200, 0, 0, 0, 0, 0, 5)}),
    ];
    for (const users of bad) {
      const {lost, all} = await save(fileOf([protectedRange(users)]));
      expect(lost).to.deep.equal([['permissions', 1]]);
      expect(rangeIn(all[1])).to.equal('<protectedRange sqref="A2:B4" name="Mine"/>');
    }
    const {lost} = await save(fileOf([protectedRange(whole, {size: 0xffffffff})]));
    expect(lost).to.deep.equal([]);
  });
});
