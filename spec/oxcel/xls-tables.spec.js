// The tables of an .xls, and that they are in the .xlsx that comes out. LibreOffice writes none, so
// they are here as the records that Excel writes (MS-XLS 2.5.266)
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, f64, cat, record, characters, label, number, formula} = X;
const text16 = text => cat(u16(text.length), characters(text));

// A look that only has a color of the cells, or a number format of the program
const pattern = color => cat(u32(0x203bffff), u16(0), u32((color << 23) >>> 0));
const numberLook = id => cat(u32(0x0237ffff), u16(0), u8(0, id));

// `[operator, number]` or `[operator, text]`
const operand = value => {
  if (!value) return Buffer.alloc(10);
  const [operator, wanted] = value;
  if (typeof wanted === 'number') return cat(u8(4, operator), f64(wanted));
  return cat(u8(6, operator), u32(0), u8(wanted.length, 1, 0, 0));
};
const criteria = (col, flags, ...values) => {
  const [one, two] = values;
  const texts = values.filter(value => typeof value[1] === 'string').map(([, text]) => characters(text));
  return cat(u16(col, flags), operand(one), operand(two), ...texts);
};

const FLAGS = {filter: 2, hadTotals: 0x40, single: 0x200};
const NONE = Buffer.alloc(0);

const columnOf = (column, i, {flags, header, source}) => {
  const {name, id = i + 1, total = 0, bits = 0, totalsLook = NONE, dataLook = NONE, filter, more = {}} = column;
  const {xml, formula: tokens, array, label: text, headerLook = NONE, server} = more;
  const all =
    bits | (xml ? 4 : 0) | (tokens ? 0x80 : 0) | (array ? 0x100 : 0) | (text ? 0x400 : 0) | (server ? 8 : 0);
  return cat(
    u32(id, 0, 0, total, totalsLook.length, 0xffffffff, all, dataLook.length, 0xffffffff),
    text16(String(id)),
    flags & FLAGS.single ? NONE : text16(name),
    totalsLook,
    dataLook,
    flags & FLAGS.filter ? cat(u32(filter ? filter.length : 0), u16(0xffff), filter || NONE) : NONE,
    xml ? cat(u16(1), u32(2, 1), text16(xml)) : NONE,
    server ? cat(u16(2), u8(1, 2)) : NONE,
    tokens ? cat(u16(tokens.length), tokens, array || NONE) : NONE,
    text ? text16(text) : NONE,
    source === 1 ? cat(u32(0, 0, 0), u8(0x50, 1), u16(0), text16('usual'), text16('[A]>1'), u32(0)) : NONE,
    source === 3 ? u32(i + 1) : NONE,
    header ? NONE : cat(u32(headerLook.length), headerLook)
  );
};

// The bytes of a table. `area` is its first and last row, and its first and last column
const bytesOf = ({area, name = '', id = 1, header = 1, totals = 0, flags = FLAGS.filter, source = 0, columns}) =>
  cat(
    u16(5),
    u8(0),
    u32(0),
    u16(1),
    u32(0),
    u16(0),
    u16(...area),
    u32(source, id, header, totals, columns.length + 1, 64),
    u16(0x1fa9, 0),
    u32(flags | 0xc0000, 0, 0, 0, 0),
    Buffer.alloc(16),
    text16(name),
    u16(columns.length),
    ...columns.map((column, i) => columnOf(column, i, {flags, header, source}))
  );
// `parts` says where it goes on in another record
const table = (options, {kind = 0x872, parts = []} = {}) => {
  const bytes = bytesOf(options);
  const ends = [...parts, bytes.length];
  return cat(
    ...ends.map((end, i) => {
      const data = bytes.subarray(i ? ends[i - 1] : 0, end);
      return i ? record(0x875, u16(0x875, 0), u32(0, 0), data) : record(kind, u16(kind, 1, ...options.area), data);
    })
  );
};
const list12 = (what, id, ...data) => record(0x877, u16(0x877, 0), u32(0, 0), u16(what), u32(id), ...data);
const style = (id, flags, name) => list12(1, id, u16(flags), text16(name));
const names = (id, name, comment) => list12(2, id, text16(name), text16(comment));
const looks = (id, list) =>
  list12(
    0,
    id,
    ...list.map((look, i) => (i < 3 ? u32(look.length, 0xffffffff) : u32(look.length))),
    ...list
  );

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const partsOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const parts = {};
  await Promise.all(Object.keys(zip.files).map(async name => (parts[name] = await zip.files[name].async('string'))));
  return parts;
};
const open = async (records, more, options) => {
  const workbook = await load(X.file(records, more), options);
  const parts = await partsOf(workbook);
  return {
    workbook,
    parts,
    sheet: workbook.worksheets[0],
    xml: parts['xl/tables/table1.xml'],
    saved: await load(await workbook.xlsx.writeBuffer()),
    warnings: workbook.warnings.map(({feature, count}) => [feature, count]),
  };
};
const attributesOf = (xml, tag) =>
  Object.fromEntries([...new RegExp(`<${tag} ([^>]*)`).exec(xml)[1].matchAll(/([\w:]+)="([^"]*)"/g)].map(([, key, value]) => [key, value]));
const plain = value => JSON.parse(JSON.stringify(value));

// the cell of these tokens and the one before it: =A2*2 in the second column
const REF = (row, col) => cat(u8(0x44), u16(row, col | 0xc000));
const twice = (row, col) => cat(REF(row, col), u8(0x1e), u16(2), u8(5));
const area = (top, bottom, col) => cat(u8(0x25), u16(top, bottom, col | 0xc000, col | 0xc000));
const sum = (top, bottom, col) => cat(area(top, bottom, col), u8(0x22, 1), u16(4));

const CELLS = [
  label(1, 1, 'Name'),
  label(1, 2, 'Price'),
  label(2, 1, 'Tea'),
  number(2, 2, 3),
  label(3, 1, 'Milk'),
  number(3, 2, 1.5),
  label(4, 1, 'All'),
  formula(4, 2, sum(2, 3, 2), {result: 4.5}),
];
const COLUMNS = [{name: 'Name'}, {name: 'Price', total: 6}];
const PRICES = {area: [1, 4, 1, 2], name: 'Prices', totals: 1, flags: FLAGS.filter | FLAGS.hadTotals, columns: COLUMNS};

(engine && engine.readXls ? describe : describe.skip)('oxcel: the tables of an .xls', () => {
  it('a table of Excel 2003, with a filter and totals', async () => {
    const {sheet, xml, saved, warnings} = await open([
      ...CELLS,
      table({
        ...PRICES,
        columns: [{name: 'Name', filter: criteria(0, 0, [2, 'Tea'])}, {name: 'Price', total: 6, filter: criteria(1, 0, [4, 1], [1, 9])}],
      }),
      style(1, 5, 'TableStyleLight8'),
    ]);
    expect(warnings).to.deep.equal([]);
    [sheet, saved.worksheets[0]].forEach(({tables}) => {
      const {Prices} = tables;
      expect(Prices.table.tableRef).to.equal('B2:C5');
      expect(Prices.table.autoFilterRef).to.equal('B2:C4');
      expect(Prices.table.totalsRow).to.equal(true);
      const [name, price] = Prices.table.columns;
      expect(name).to.include({name: 'Name', totalsRowLabel: 'All', filterButton: true});
      expect(plain(name.filter.children)).to.deep.equal([{tag: 'filter', attributes: {val: 'Tea'}, children: []}]);
      expect(price).to.include({name: 'Price', totalsRowFunction: 'sum', customFiltersAnd: true});
      expect(price.customFilters).to.deep.equal([
        {operator: 'greaterThan', val: '1'},
        {operator: 'lessThan', val: '9'},
      ]);
      expect(Prices.table.style).to.deep.equal({
        theme: 'TableStyleLight8',
        showFirstColumn: true,
        showLastColumn: false,
        showRowStripes: true,
        showColumnStripes: false,
      });
      expect(Prices.table.rows).to.deep.equal([
        ['Tea', 3],
        ['Milk', 1.5],
      ]);
    });
    expect(attributesOf(xml, 'table')).to.include({id: '1', name: 'Prices', displayName: 'Prices', ref: 'B2:C5', totalsRowCount: '1'});
  });

  it('a name that Excel does not take in an .xlsx gets a line, as that of a range', async () => {
    for (const [name, right] of [['TAX2010', '_TAX2010'], ['my list', 'my_list'], ['R2D2', '_R2D2'], ['List1', 'List1']]) {
      const {xml, sheet, warnings} = await open([...CELLS, table(PRICES), names(1, name, '')]);
      expect(warnings).to.deep.equal([]);
      expect(attributesOf(xml, 'table')).to.include({displayName: right});
      expect(sheet.getTable('Prices').table.displayName).to.equal(right);
      const other = await open([...CELLS, table({...PRICES, name})]);
      expect(attributesOf(other.xml, 'table')).to.include({name: right, displayName: right});
    }
  });

  it('a table that goes on in other records', async () => {
    const whole = await open([...CELLS, table(PRICES)]);
    // one of them in the middle of a name
    const at = bytesOf(PRICES).indexOf('Price', 150) + 2;
    const cut = await open([...CELLS, table(PRICES, {parts: [40, at, at + 1]})]);
    expect(cut.warnings).to.deep.equal([]);
    expect(cut.xml).to.equal(whole.xml);
    expect(cut.xml).to.include('name="Price"');
  });

  it('what only Excel 2007 has: a label, a formula of the user, the looks of the parts and a comment', async () => {
    const {sheet, xml, parts, saved, warnings} = await open([
      ...CELLS,
      table(
        {
          ...PRICES,
          name: '',
          id: 7,
          columns: [
            {name: 'Name', id: 4, more: {label: 'All'}},
            {name: 'Price', id: 2, total: 9, more: {formula: sum(2, 3, 2)}, totalsLook: numberLook(4), dataLook: numberLook(2)},
          ],
        },
        {kind: 0x878}
      ),
      looks(7, [pattern(10), numberLook(14), NONE, NONE, pattern(11), NONE]),
      style(7, 2, 'TableStyleDark1'),
      names(7, 'Costs', 'What we pay'),
    ]);
    expect(warnings).to.deep.equal([]);
    expect(Object.keys(sheet.tables)).to.deep.equal(['Costs']);
    const [first, second] = sheet.getTable('Costs').table.columns;
    expect(first.totalsRowLabel).to.equal('All');
    expect(second).to.include({totalsRowFunction: 'custom', totalsRowFormula: 'SUM(C3:C4)'});
    expect(second.style.numFmt).to.equal('0.00');

    const root = attributesOf(xml, 'table');
    expect(root).to.include({id: '7', name: 'Costs', displayName: 'Costs', comment: 'What we pay'});
    expect(root).not.to.have.any.keys('totalsRowDxfId', 'tableBorderDxfId');
    const dxfs = parts['xl/styles.xml'].match(/<dxf>.*?<\/dxf>/g);
    expect(dxfs[root.headerRowDxfId]).to.include('<bgColor rgb="FFFF0000"/>');
    expect(dxfs[root.dataDxfId]).to.include('formatCode="0.00%"');
    expect(dxfs[root.headerRowBorderDxfId]).to.include('<bgColor rgb="FF00FF00"/>');
    const [, one, two] = xml.split('<tableColumn ');
    expect(one).to.include('id="4"');
    expect(two).to.include('id="2"');
    expect(dxfs[/totalsRowDxfId="(\d+)"/.exec(two)[1]]).to.include('formatCode="#,##0.00"');
    expect(dxfs[/dataDxfId="(\d+)"/.exec(two)[1]]).to.include('formatCode="0.00"');
    expect(two).to.include('<totalsRowFormula>SUM(C3:C4)</totalsRowFormula>');
    expect(saved.worksheets[0].getTable('Costs').table.columns[1].totalsRowFormula).to.equal('SUM(C3:C4)');
  });

  it('a look has numbers of its own for the formats of the program, and may give a text its usual color', async () => {
    const font = Buffer.alloc(118);
    u32(0xffffffff, 2, 400, 0).copy(font, 64);
    u32(0x7fff, 0, 0x9a, 1, 1, 1).copy(font, 80);
    const usualColor = cat(u32(0x043fffff), u16(0), font);
    const make = look => open([...CELLS, table({...PRICES, columns: [{name: 'Name', dataLook: look}, COLUMNS[1]]})]);
    const styles = [];
    for (const look of [21, 30, 14, 0].map(numberLook).concat(usualColor)) {
      const {saved} = await make(look);
      styles.push(plain(saved.worksheets[0].getTable('Prices').table.columns[0].style));
    }
    expect(styles.map(({numFmt}) => numFmt || '')).to.deep.equal(['d-mmm', '@', '0.00%', 'General', '']);
    expect(styles[4].font.color).to.deep.equal({auto: true});
  });

  it('a total that is an array formula, with constants of its own', async () => {
    // =SUM(C3:C4*{1;2}), and after it the values of the array
    const tokens = cat(area(2, 3, 2), u8(0x60), Buffer.alloc(7), u8(5), u8(0x22, 1), u16(4));
    const array = cat(u8(0), u16(1), u8(1), f64(1), u8(1), f64(2));
    const columns = [
      {name: 'Name', total: 9, more: {formula: tokens, array}},
      {name: 'Price', total: 6},
    ];
    const {xml, saved, warnings} = await open([...CELLS, table({...PRICES, columns}, {kind: 0x878})]);
    expect(warnings).to.deep.equal([]);
    expect(xml).to.include('<totalsRowFormula array="1">SUM(C3:C4*{1;2})</totalsRowFormula>');
    const [first, second] = saved.worksheets[0].getTable('Prices').table.columns;
    expect(first.totalsRowArray).to.equal(true);
    expect(second).to.include({name: 'Price', totalsRowFunction: 'sum'});
  });

  it('a table without a header', async () => {
    const columns = [{name: 'Column1', more: {headerLook: pattern(10)}}, {name: 'Column2'}];
    const options = {area: [2, 3, 1, 2], name: 'Bare', header: 0, flags: 0, columns};
    const {sheet, xml, parts, warnings} = await open([...CELLS, table(options, {kind: 0x878})]);
    expect(warnings).to.deep.equal([]);
    expect(sheet.getTable('Bare').table.headerRow).to.equal(false);
    expect(sheet.getTable('Bare').table.rows).to.have.length(2);
    expect(attributesOf(xml, 'table')).to.include({ref: 'B3:C4', headerRowCount: '0', totalsRowShown: '0'});
    expect(xml).not.to.include('<autoFilter');
    const id = /<tableColumn [^>]*headerRowDxfId="(\d+)"/.exec(xml)[1];
    expect(parts['xl/styles.xml'].match(/<dxf>.*?<\/dxf>/g)[id]).to.include('FFFF0000');
  });

  describe('the filters of Excel 2007', () => {
    // a filter of the table `id`, or of the sheet
    const filter = (id, col, {hidden = 0, kind = 0, moment = 0, values = [], look = NONE}) =>
      cat(
        record(0x87e, u16(0x87e, 0), u32(0, 0), u16(col), u32(hidden, kind, moment, values.length, 0), u16(0), u32(0, id), Buffer.alloc(16), look),
        ...values.map(value => record(0x87f, u16(0x87f, 0), u32(0, 0), operand([2, value]), characters(value)))
      );
    const NO_TABLE = 0xffffffff;

    it('go to their table', async () => {
      const {sheet, xml, parts, saved, warnings} = await open([
        ...CELLS,
        table(PRICES),
        filter(1, 0, {values: ['Tea', 'Milk', 'Salt']}),
        filter(1, 1, {kind: 1, look: pattern(10)}),
      ]);
      expect(warnings).to.deep.equal([]);
      expect(sheet.autoFilter).to.equal(undefined);
      const [name, price] = sheet.getTable('Prices').table.columns;
      expect(name.filter.children.map(({attributes}) => attributes.val)).to.deep.equal(['Tea', 'Milk', 'Salt']);
      expect(price.filter.tag).to.equal('colorFilter');
      const id = /<colorFilter dxfId="(\d+)"/.exec(xml)[1];
      expect(parts['xl/styles.xml'].match(/<dxf>.*?<\/dxf>/g)[id]).to.include('FFFF0000');
      const [, again] = saved.worksheets[0].getTable('Prices').table.columns;
      expect(again.filter.style.fill.bgColor).to.deep.equal({argb: 'FFFF0000'});
    });

    it('a column without the arrow, in a table and in a sheet', async () => {
      // _FilterDatabase of the sheet, =Sheet1!$E$1:$F$9
      const range = cat(u8(0x3b), u16(0, 0, 8, 4, 5));
      const name = record(0x18, u16(0x20), u8(0, 1), u16(range.length, 0, 1), u32(0), u8(0, 13), range);
      const {xml, parts, sheet, warnings} = await open(
        [
          ...CELLS,
          record(0x9d, u16(2)),
          table({...PRICES, columns: [{name: 'Name', bits: 3}, COLUMNS[1]]}),
          filter(NO_TABLE, 1, {hidden: 1}),
        ],
        {after: [record(0x1ae, u16(1, 0x401)), record(0x17, u16(1, 0, 0, 0)), name]}
      );
      expect(warnings).to.deep.equal([]);
      expect(sheet.getTable('Prices').table.columns.map(({filterButton}) => filterButton)).to.deep.equal([false, true]);
      expect(xml).to.include('<filterColumn colId="0" hiddenButton="1"/>');
      expect(parts['xl/worksheets/sheet1.xml']).to.include(
        '<autoFilter ref="E1:F9"><filterColumn colId="1" hiddenButton="1"/></autoFilter>'
      );
    });

    it('one that is not known does not take the table away', async () => {
      const {sheet, warnings} = await open([...CELLS, table(PRICES), filter(1, 0, {moment: 200}), filter(1, 9, {values: ['a']})]);
      expect(warnings).to.deep.equal([['tableParts', 2]]);
      expect(sheet.getTable('Prices').table.columns[0]).to.include({name: 'Name', filterButton: true});
    });
  });

  it('how it is sorted, without the row of the header', async () => {
    const sort = parent =>
      cat(
        record(0x895, u16(0x895, 0), u32(0, 0), u16(8), u32(1, 3, 1, 2), u32(1, parent)),
        record(0x87f, u16(0x87f, 0), u32(0, 0), u16(1), u32(1, 3, 2, 2), u32(0, 0, 0))
      );
    const {xml, warnings} = await open([...CELLS, table(PRICES), sort(1), sort(8)]);
    expect(warnings).to.deep.equal([]);
    expect(xml.match(/<sortState.*?<\/sortState>/g)).to.deep.equal([
      '<sortState ref="B3:C4"><sortCondition descending="1" ref="C2:C4"/></sortState>',
    ]);
  });

  describe('the formula of a column', () => {
    const columns = [{name: 'Name'}, {name: 'Price'}, {name: 'Twice', bits: 0x800}];
    const make = formulas =>
      open([
        ...CELLS.slice(0, 6),
        label(1, 3, 'Twice'),
        ...formulas.map((tokens, i) => (tokens ? formula(2 + i, 3, tokens, {result: 1}) : number(2 + i, 3, 1))),
        table({area: [1, 1 + formulas.length, 1, 3], name: 'T', columns}),
      ]);

    it('is that of its cells', async () => {
      const {xml, warnings} = await make([twice(2, 2), twice(3, 2), twice(4, 2)]);
      expect(warnings).to.deep.equal([]);
      expect(xml).to.include('<calculatedColumnFormula>C3*2</calculatedColumnFormula>');
    });

    it('is as in the first cell, also if that one has another', async () => {
      const {xml, warnings} = await make([null, twice(3, 2), twice(4, 2), twice(4, 2)]);
      expect(warnings).to.deep.equal([]);
      expect(xml).to.include('<calculatedColumnFormula>C3*2</calculatedColumnFormula>');
    });

    it('is not there if the cells do not say it', async () => {
      const {xml, warnings} = await make([twice(2, 2), null, null, twice(2, 2)]);
      expect(warnings).to.deep.equal([['tableParts', 1]]);
      expect(xml).to.include('name="Twice"');
      expect(xml).not.to.include('calculatedColumnFormula');
    });
  });

  it('a table of a query, of an XML file and of a server', async () => {
    const make = (source, more) =>
      open([...CELLS, table({...PRICES, source, columns: COLUMNS.map(column => ({...column, more}))}, {kind: 0x878})]);
    // without its query
    const query = await make(3);
    expect(query.warnings).to.deep.equal([['tableParts', 1]]);
    const xml = await make(2, {xml: '/a/b'});
    expect(xml.warnings).to.deep.equal([['tableParts', 2]]);
    const server = await make(1, {server: true});
    expect(server.warnings).to.deep.equal([['tableParts', 1]]);
    [query, xml, server].forEach(({sheet}) => {
      expect(sheet.getTable('Prices').table.columns.map(({name}) => name)).to.deep.equal(['Name', 'Price']);
    });
  });

  describe('a table of a query', () => {
    const old = (kind, ...data) => record(kind, u16(kind, 0), ...data);
    const query = id =>
      cat(
        record(0x1ad, u16(0x249, 16, 18), u32(0), text16('Sales'), u16(0)),
        record(0xdc, u16(1 | 8, 0, 0, 0, 0, 1)),
        record(0xcd, u16(5), characters('DSN=x')),
        old(0x802, u32(0, 3), u8(0, 0, 16, 0), text16('Sales'), u16(0)),
        record(0x806, u16(0x806, 1, 1, 4, 1, 2, 28, 12), u32(0x02000007, 0, 2, 0, 3), u16(0, 0), u32(id)),
        ...['a', 'b'].map((name, i) => old(0x807, u32(0, i + 1, id), text16(name)))
      );
    const range = cat(u8(0x3b), u16(0, 1, 4, 1, 2));
    const after = [
      record(0x1ae, u16(1, 0x401)),
      record(0x17, u16(1, 0, 0, 0)),
      record(0x18, u16(1), u8(0, 5), u16(range.length, 0, 1), u32(0), characters('Sales'), range),
    ];
    const columns = [{name: 'Name', id: 7}, {name: 'Price', id: 4, total: 6}];
    const from = {...PRICES, id: 3, source: 3, columns};
    const QUERY = 'xl/queryTables/queryTable1.xml';
    const PARTS = ['xl/tables/_rels/table1.xml.rels', 'xl/worksheets/_rels/sheet1.xml.rels'];

    it('has the query, and both know their columns', async () => {
      const {xml, parts, warnings, saved} = await open([...CELLS, query(3), table(from)], {after});
      expect(warnings).to.deep.equal([]);
      expect(attributesOf(xml, 'table').tableType).to.equal('queryTable');
      expect(xml).to.match(
        /<tableColumn id="7" name="Name"[^>]* queryTableFieldId="1" uniqueName="7"\/><tableColumn id="4" name="Price"[^>]* queryTableFieldId="2" uniqueName="4"\/>/
      );
      expect(parts[QUERY]).to.include('<queryTableField id="1" name="a" tableColumnId="7"/><queryTableField id="2" name="b" tableColumnId="4"/>');
      expect(parts[PARTS[0]]).to.include('Target="../queryTables/queryTable1.xml"');
      expect(parts[PARTS[1]]).not.to.include('queryTable');
      const again = await partsOf(saved);
      [...PARTS, QUERY, 'xl/connections.xml', 'xl/tables/table1.xml'].forEach(name => expect(again[name], name).to.equal(parts[name]));
    });

    it('has its connection with the XML that a program put in the file', async () => {
      const Workbook = X.stream({sheets: [{name: 'Sheet1', records: [...CELLS, query(3), table(from)]}], after});
      const workbook = await load(X.container({Workbook, MsoDataStore: {one: {Item: Buffer.from('<a/>'), Properties: undefined}}}));
      const parts = await partsOf(workbook);
      const inBook = parts['xl/_rels/workbook.xml.rels'];
      expect(inBook).to.include('Target="connections.xml"').and.to.include('Target="../customXml/item1.xml"');
      expect(parts['xl/connections.xml']).to.include('<connection id="1"');
      expect(parts['customXml/item1.xml']).to.equal('<a/>');
    });

    it('that is gone takes the query with it, and leaves the connection', async () => {
      const {workbook} = await open([...CELLS, query(3), table(from)], {after});
      workbook.worksheets[0].removeTable('Prices');
      const parts = await partsOf(workbook);
      expect(Object.keys(parts).filter(name => /queryTable/.test(name))).to.deep.equal([]);
      expect(parts['xl/connections.xml']).to.include('DSN=x');
    });

    it('that cannot be read leaves the query in the sheet', async () => {
      const wrong = table({...from, columns: [{name: 'Name'}, {name: 'Price'}], area: [2, 4, 1, 2]});
      for (const other of [wrong, table({...PRICES, id: 3})]) {
        const {parts} = await open([...CELLS, query(3), other], {after});
        const [name] = /queryTables\/queryTable\d\.xml/.exec(parts[PARTS[1]]);
        expect(parts[`xl/${name}`]).to.include('<queryTableField id="1" name="a"/>');
      }
      const {parts, warnings} = await open([...CELLS, query(3), table(from)], {after}, {ignoreNodes: ['tableParts']});
      expect(warnings).to.deep.equal([]);
      expect(parts[PARTS[1]]).to.include('queryTable1.xml');
    });

    it('and the query is not there', async () => {
      const {xml, warnings} = await open([...CELLS, table(from)], {after});
      expect(warnings).to.deep.equal([['tableParts', 1]]);
      expect(xml).not.to.include('query');
    });
  });

  it('the cells stay as they are, and the table can change', async () => {
    const {workbook, sheet} = await open(
      [...CELLS.slice(0, 5), number(3, 2, 1.5, 1), table({...PRICES, area: [1, 3, 1, 2], totals: 0})],
      {globals: [X.font('Arial'), X.xf(), X.xf({format: 10})]}
    );
    expect(sheet.getCell('C4').numFmt).to.equal('0.00%');
    expect(sheet.getCell('C3').numFmt).to.equal(undefined);
    const prices = sheet.getTable('Prices');
    prices.addRow(['Salt', 2]);
    prices.commit();
    const saved = await load(await workbook.xlsx.writeBuffer());
    const [again] = saved.worksheets;
    expect(again.getTable('Prices').table.tableRef).to.equal('B2:C5');
    expect(again.getCell('B5').value).to.equal('Salt');
    expect(again.getCell('C4').numFmt).to.equal('0.00%');
  });

  it('nobody has to read them', async () => {
    const workbook = await load(X.file([...CELLS, table(PRICES)]), {ignoreNodes: ['tableParts']});
    expect(workbook.worksheets[0].tables).to.deep.equal({});
    const empty = await load(X.file([...CELLS, table(PRICES)]), {ignoreNodes: ['sheetData']});
    expect(empty.worksheets[0].getTable('Prices').table.tableRef).to.equal('B2:C5');
  });

  describe('what cannot be a table', () => {
    const isLost = async records => {
      const {workbook, sheet, parts, warnings} = await open([...CELLS, ...records]);
      expect(warnings).to.deep.equal([['tables', 1]]);
      expect(workbook.warnings[0]).to.include({worksheet: 'Sheet1'});
      expect(workbook.warnings[0].message).to.be.a('string');
      expect(sheet.getCell('B2').value).to.equal('Name');
      return {sheet, parts};
    };

    it('the header has other cells', async () => {
      await isLost([table({...PRICES, area: [2, 4, 1, 2]})]);
      await isLost([label(1, 2, 'NAME'), table(PRICES)]);
    });

    it('two are in the same place, or have the same name', async () => {
      const {sheet} = await isLost([table(PRICES), table({...PRICES, id: 2, name: 'Other'})]);
      expect(Object.keys(sheet.tables)).to.deep.equal(['Prices']);
      const cells = [label(9, 1, 'Name'), label(9, 2, 'Price')];
      await isLost([...cells, table(PRICES), table({...PRICES, id: 2, totals: 0, area: [9, 10, 1, 2]})]);
    });

    it('one cell of an XML file', async () => {
      const columns = [{name: 'Name', more: {xml: '/a'}}];
      await isLost([table({area: [1, 1, 1, 1], source: 2, header: 0, flags: FLAGS.single, columns})]);
    });

    it('it is cut, at any place', async () => {
      const bytes = bytesOf(PRICES);
      const at = size => record(0x872, u16(0x872, 1, ...PRICES.area), bytes.subarray(0, size));
      for (let size = 0; size < bytes.length; size += 9) await isLost([at(size)]);
    });

    it('the columns are not as many as those of its cells', async () => {
      await isLost([table({...PRICES, area: [1, 4, 1, 3]})]);
      await isLost([table({...PRICES, area: [4, 1, 1, 2]})]);
    });
  });

  it('the style that new tables get', async () => {
    const wide = text => Buffer.from(text, 'utf16le');
    const dataOf = (table_, pivot) => Buffer.concat([
      u16(0x88e, 0), Buffer.alloc(8), u32(144), u16(table_.length, pivot.length), wide(table_), wide(pivot),
    ]);
    const newStyles = (table_, pivot) => record(0x88e, dataOf(table_, pivot));
    const styleOf = async (...globals) => {
      const {parts, saved, warnings} = await open(CELLS, {globals});
      expect(warnings).to.deep.equal([]);
      const [found] = /<tableStyles[^>]*>/.exec(parts['xl/styles.xml']);
      expect((await partsOf(saved))['xl/styles.xml']).to.include(found);
      return /defaultTableStyle="(\w+)" defaultPivotStyle="(\w+)"/.exec(found).slice(1);
    };
    const USUAL = ['TableStyleMedium2', 'PivotStyleLight16'];
    expect(await styleOf(newStyles('TableStyleMedium9', 'PivotStyleDark3'))).to.deep.equal(['TableStyleMedium9', 'PivotStyleDark3']);
    expect(await styleOf(newStyles(...USUAL))).to.deep.equal(USUAL);
    expect(await styleOf()).to.deep.equal(USUAL);
    // one that a user made is not read, and Excel repairs a file with a name that it does not find
    expect(await styleOf(newStyles('Mine', 'PivotStyleDark3'))).to.deep.equal(USUAL);
    // a name that is cut
    const whole = dataOf('TableStyleMedium9', 'PivotStyleDark3');
    // eslint-disable-next-line no-await-in-loop
    for (let size = 0; size < whole.length; size += 7) expect(await styleOf(record(0x88e, whole.subarray(0, size)))).to.deep.equal(USUAL);
  });
});
