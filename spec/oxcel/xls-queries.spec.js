// The queries of an .xls to pages, text files and databases, and that they are in the .xlsx that comes
// out. LibreOffice writes only those to pages, so the rest are here as the records that Excel writes
// (MS-XLS 2.1.7.20.5 and 2.4.84)
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, f64, cat, record, characters, text16, label, number} = X;
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const read = name => fs.readFileSync(path.join(__dirname, 'data/xls', name));
const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const partsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const parts = {};
  await Promise.all(Object.keys(zip.files).map(async name => (parts[name] = await zip.files[name].async('string'))));
  return parts;
};
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
// the parts of the file that comes out, and of the one that comes out once it is read again
const open = async (bytes, change = () => {}, options) => {
  const workbook = await load(bytes, options);
  change(workbook);
  const saved = await workbook.xlsx.writeBuffer();
  const parts = await partsOf(saved);
  const again = await partsOf(await (await load(saved)).xlsx.writeBuffer());
  Object.keys(parts).filter(name => /connections|queryTables/.test(name)).forEach(name => expect(again[name], name).to.equal(parts[name]));
  return {workbook, parts, warnings: warningsOf(workbook)};
};
const attributesOf = (xml, tag) =>
  Object.fromEntries([...new RegExp(`<${tag}\\b([^>]*)`).exec(xml)[1].matchAll(/([\w:]+)="([^"]*)"/g)].map(([, key, value]) => [key, value]));
const connectionsOf = parts => (parts['xl/connections.xml'].match(/<connection .*?<\/connection>|<connection [^>]*\/>/g) || []);
const inside = xml => xml.replace(/^<connection [^>]*>|<\/connection>$/g, '');

// ---------------------------------------------------------------------------------------------
// records

const NOTHING = Buffer.alloc(0);
const sx = text => record(0xcd, u16(text.length), characters(text));
const old = (kind, ...data) => record(kind, u16(kind, 0), ...data);
const qsi = (name, {flags = 0x249, format = 16, formats = 0x12} = {}) => record(0x1ad, u16(flags, format, formats), u32(0), text16(name), u16(0));
// `texts` has the records with each text: {command, connection, url, post, saved}
const source = (kind, {command = [], connection = [], url = [], post = [], saved = [], params = [], bits = 0}) =>
  cat(
    record(
      0xdc,
      u16(
        kind | (connection.length ? 8 : 0) | (command.length ? 16 : 0) | (saved.length ? 32 : 0) | (url.length ? 64 : 0) | bits,
        params.length,
        command.length || url.length,
        post.length,
        saved.length,
        connection.length
      )
    ),
    ...[...command, ...connection, ...url, ...post].map(sx),
    ...params.map(([name, sql, flags, kindOfValue, fVal, value]) => cat(sx(name), record(0xdc, u16(sql, flags, kindOfValue, fVal), value))),
    ...saved.map(sx)
  );
const tag = (name, {layout = 3, pivot = 0} = {}) => old(0x802, u16(pivot, 0), u32(layout), u8(0, 0, 16, 0), text16(name), u16(0));
const extra = (kind, {flags = 0, options = 0, has = 0, refreshed = 3, minimum = 0, ole = 0, interval = 0, look = 1, asks = []} = {}) =>
  old(0x803, u16(kind, flags, options, has), u8(3, refreshed, minimum, 0), u16(0, ole, 0, interval, look, asks.length, ...asks));
const file = ({flags, row, delimiters, decimal = '.', thousands = ',', columns = [[0, 0]], name}) =>
  cat(u16(flags, 0), u32(row, delimiters, columns.length), Buffer.from(decimal + thousands), ...columns.map(column => u32(...column)), text16(name));
const oleText = (flags, ...texts) => cat(old(0x80a, u16(flags, texts.length), u32(0)), ...texts.map(text => old(0x804, text16(text))));
const more = (kind, ...data) => old(0x864, u8(...kind), ...data);
const longer = (kind, total, text) => more(kind, u32(total), u16(0), text16(text));
// `range` is the first and last row, and the first and last column
const answer = ({range, flags = 0x02000007 | (12 << 26), next = 9, left = 0, right = 0, table = 0, deleted = []}, fields) =>
  cat(
    record(
      0x806,
      u16(0x806, 1, ...range, 28, 12),
      u32(flags, 0, fields.length, deleted.length, next),
      u16(left, right),
      u32(table),
      ...deleted.map(text16)
    ),
    ...fields.map(([bits, id, name]) => old(0x807, u32(bits, id, table), text16(name)))
  );

// a text of a connection, in pieces
const long = (...texts) => cat(u32(texts.join('').length), ...texts.filter(Boolean).map(text16));
const longs = (...texts) => cat(u16(texts.length), ...texts.map(text => long(text)));
const connection = (kind, {bits = 0x140, params = [], state = 0, options = 0, interval = 0, look = 1, reconnect = 0, credentials = 0, texts = [], data = NOTHING, command = [], saved = [], page = [], target = u8(0)}) => {
  const [dataFile = '', odc = '', name = '', about = '', signOn = '', tables] = texts;
  return old(
    0x876,
    u16(kind, bits | (tables ? 4 : 0), params.length, 0, state, options),
    u8(4, 4, 1),
    u16(interval, look),
    u32(reconnect),
    u8(credentials, 0),
    ...[dataFile, odc, name, about, signOn].map(text => long(text)),
    tables ? long(tables) : NOTHING,
    ...params,
    data,
    longs(...command),
    longs(...saved),
    longs(...page),
    target
  );
};
const query = text => cat(u8(1), long(text));

// a name for A1:C3 of the first sheet, that the user does not see
const nameOf = (name, sheet = 1) => {
  const range = cat(u8(0x3b), u16(0, 0, 2, 0, 2));
  return record(0x18, u16(1), u8(0, name.length), u16(range.length, 0, sheet), u32(0), characters(name), range);
};
const LINKS = [record(0x1ae, u16(1, 0x401)), record(0x17, u16(1, 0, 0, 0))];
const CELLS = [label(0, 0, 'Name'), label(0, 1, 'Price'), number(1, 1, 3)];
const book = (records, {names = ['Sales'], connections = []} = {}) =>
  X.file([...CELLS, ...records], {after: [...LINKS, ...names.map(name => nameOf(name)), ...connections]});

const DATABASE = {command: ['SELECT a', ' FROM b'], connection: ['DSN=mine;', 'UID=me']};
const database = (name = 'Sales', options = {}) => cat(qsi(name), source(1, {...DATABASE, ...options}), tag(name), extra(1));

(engine && engine.readXls ? describe : describe.skip)('oxcel: the queries of an .xls', () => {
  it('those to pages, from a file of LibreOffice', async () => {
    const original = await partsOf(read('queries.xlsx'));
    const {parts, warnings} = await open(read('queries.xls'));
    expect(warnings).to.deep.equal([]);
    const [mine, theirs] = [parts, original].map(connectionsOf);
    expect(mine).to.have.length(2);
    mine.forEach((xml, i) => {
      // LibreOffice gives other names, and does not write these two
      const {name, refreshedVersion, ...now} = attributesOf(xml, 'connection');
      const {name: oldName, refreshedVersion: oldVersion, ...before} = attributesOf(theirs[i], 'connection');
      expect(now).to.deep.equal(before);
      const {sourceData, ...page} = attributesOf(theirs[i], 'webPr');
      expect(attributesOf(xml, 'webPr')).to.deep.equal({...page, htmlFormat: 'all'});
      expect(attributesOf(parts[`xl/queryTables/queryTable${i + 1}.xml`], 'queryTable')).to.include({name, connectionId: String(i + 1)});
      expect(parts['xl/workbook.xml']).to.include(`<definedName name="${name}"`);
      expect(parts['xl/worksheets/_rels/sheet1.xml.rels']).to.include(`Type="${REL}/queryTable" Target="../queryTables/queryTable${i + 1}.xml"`);
    });
    expect(parts['xl/_rels/workbook.xml.rels']).to.include(`Type="${REL}/connections" Target="connections.xml"`);
    expect(parts['[Content_Types].xml'].match(/queryTable\+xml/g)).to.have.length(2);
    expect(parts['[Content_Types].xml']).to.include('spreadsheetml.connections+xml');
  });

  it('a database, with the texts in many records', async () => {
    const {parts, warnings} = await open(book([database('Sales', {saved: ['SELECT a FROM', ' all']})]));
    expect(warnings).to.deep.equal([]);
    expect(parts['xl/connections.xml']).to.include(
      '<connection id="1" name="Sales" type="1" refreshedVersion="3" background="1" saveData="1">' +
        '<dbPr connection="DSN=mine;UID=me" command="SELECT a FROM b" serverCommand="SELECT a FROM all"/></connection>'
    );
    expect(attributesOf(parts['xl/queryTables/queryTable1.xml'], 'queryTable')).to.deep.equal({
      xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      name: 'Sales',
      connectionId: '1',
      autoFormatId: '16',
      applyNumberFormats: '0',
      applyBorderFormats: '0',
      applyFontFormats: '1',
      applyPatternFormats: '1',
      applyAlignmentFormats: '0',
      applyWidthHeightFormats: '0',
    });
  });

  it('all the options of a query', async () => {
    const all = cat(qsi('Sales', {flags: 0x24be, format: 3, formats: 0x3f}), source(1, DATABASE), tag('Sales', {layout: 0}), extra(1));
    const {parts} = await open(book([all]));
    const {xmlns, name, connectionId, ...options} = attributesOf(parts['xl/queryTables/queryTable1.xml'], 'queryTable');
    expect(options).to.deep.equal({
      headers: '0',
      rowNumbers: '1',
      disableRefresh: '1',
      firstBackgroundRefresh: '1',
      refreshOnLoad: '1',
      growShrinkType: 'overwriteClear',
      fillFormulas: '1',
      removeDataOnSave: '1',
      disableEdit: '1',
      preserveFormatting: '0',
      adjustColumnWidth: '0',
      autoFormatId: '3',
      applyNumberFormats: '1',
      applyBorderFormats: '1',
      applyFontFormats: '1',
      applyPatternFormats: '1',
      applyAlignmentFormats: '1',
      applyWidthHeightFormats: '1',
    });
    const clears = await open(book([cat(qsi('Sales', {flags: 0x211}), source(1, DATABASE))]));
    const cleared = attributesOf(clears.parts['xl/queryTables/queryTable1.xml'], 'queryTable');
    expect(cleared).to.include({growShrinkType: 'insertClear', backgroundRefresh: '0'}).and.not.to.have.property('firstBackgroundRefresh');
  });

  it('parameters: a question, values and a cell, that follows the name of its sheet', async () => {
    const cellOf = tokens => cat(u16(tokens.length), tokens);
    const params = [
      ['Who', 12, 0, 0, 0, cat(u16(4), characters('Who?'), u8(0))],
      ['Number', 8, 1, 1, 0, f64(1.5)],
      ['Text', -9, 1, 2, 0, cat(u16(3), characters('a"b'), u8(0))],
      ['Yes', 0, 1, 4, 1, NOTHING],
      ['Whole', 4, 1, 0x800, 0, u32(-7)],
      ['There', 0, 2, 0, 0, cellOf(cat(u8(0x3a), u16(0, 4, 5)))],
      ['Here', 0, 2, 0, 0, cellOf(cat(u8(0x44), u16(0, 1)))],
    ];
    const bytes = book([cat(qsi('Sales'), source(1, {...DATABASE, params, saved: ['x']}), tag('Sales'), extra(1, {asks: [0, 1, 1, 1, 1, 10, 2]}))]);
    const expected = sheet =>
      '<parameters count="7"><parameter name="Who" sqlType="12" prompt="Who?"/>' +
      '<parameter name="Number" sqlType="8" parameterType="value" double="1.5"/>' +
      '<parameter name="Text" sqlType="-9" parameterType="value" string="a&quot;b"/>' +
      '<parameter name="Yes" parameterType="value" boolean="1"/>' +
      '<parameter name="Whole" sqlType="4" parameterType="value" integer="-7"/>' +
      `<parameter name="There" refreshOnChange="1" parameterType="cell" cell="${sheet}!$F$5"/>`;
    const {parts, warnings} = await open(bytes);
    expect(warnings).to.deep.equal([]);
    expect(parts['xl/connections.xml']).to.include(expected('Sheet1'));
    expect(parts['xl/connections.xml']).to.include('<parameter name="Here" parameterType="cell" cell="&apos;Sheet1&apos;!$B$1"/></parameters>');
    expect(parts['xl/connections.xml']).to.include('serverCommand="x"');
    const renamed = await open(bytes, workbook => (workbook.worksheets[0].name = 'Other'));
    expect(renamed.parts['xl/connections.xml']).to.include(expected('&apos;Other&apos;')).and.include('cell="&apos;Other&apos;!$B$1"');
  });

  it('a cell of a parameter that is not known', async () => {
    const wrong = [u8(0x3a, 0, 0, 0, 0, 0, 0), cat(u16(1), u8(0x16)), cat(u16(7), u8(0x3a), u16(9, 4, 5)), NOTHING];
    for (const tokens of wrong) {
      const params = [['A', 0, 2, 0, 0, tokens], ['B', 0, 1, 4, 1, NOTHING]];
      const {parts, warnings} = await open(book([database('Sales', {params})]));
      expect(warnings).to.deep.equal([['queryParts', 1]]);
      expect(parts['xl/connections.xml']).to.include('<parameters count="1"><parameter name="B"');
    }
  });

  it('a page, with some of its tables', async () => {
    const page = cat(
      qsi('Sales', {flags: 0x369}),
      source(4, {url: ['http://example.com/', '?a=1&b=2'], post: ['c=', '3'], bits: 0x100}),
      tag('Sales'),
      extra(4, {flags: 4, options: 0x3f, has: 2, interval: 15, look: 2}),
      old(0x804, text16('1,"Prices, all",3,"a ""b"""')),
      more([5, 0], u32(5), u16(0), text16('Sales')),
      longer([6, 4], 6, 'http:/'),
      longer([6, 4], 0, '/a'),
      more([6, 255], u32(0), u16(0)),
      more([5, 255], u32(0), u16(0))
    );
    const {parts, warnings} = await open(book([page]));
    expect(warnings).to.deep.equal([]);
    const [xml] = connectionsOf(parts);
    expect(attributesOf(xml, 'connection')).to.include({interval: '15', refreshOnLoad: '1', type: '4'});
    expect(inside(xml)).to.equal(
      '<webPr sourceData="1" parsePre="1" consecutive="1" firstRow="1" xl97="1" textDates="1" xl2000="1" ' +
        'url="http://example.com/?a=1&amp;b=2" post="c=3" htmlTables="1" htmlFormat="rtf" editPage="http://a">' +
        '<tables count="4"><x v="1"/><s v="Prices, all"/><x v="3"/><s v="a &quot;b&quot;"/></tables></webPr>'
    );
  });

  it('the ends of the lines of a text, and what looks like the number of a character', async () => {
    const command = 'SELECT a\r\nFROM b\tWHERE c = \'_x0020_\' AND d > "e"';
    const {parts, warnings} = await open(book([database('Sales', {command: [command]})]));
    expect(warnings).to.deep.equal([]);
    let known;
    const parser = new SaxesParser();
    parser.on('opentag', ({name, attributes}) => name === 'dbPr' && (known = attributes.command));
    parser.write(parts['xl/connections.xml']).close();
    expect(known).to.equal(command.replace('_x0020_', '_x005F_x0020_'));
  });

  it('a text file with characters that only Excel knows', async () => {
    const text = flags => cat(qsi('Sales'), source(6, {}), tag('Sales'), extra(6, {has: 1}), old(0x805, file({flags, row: 1, delimiters: 1, name: 'a'})));
    expect((await open(book([text(0x88e7)]))).warnings).to.deep.equal([['queryParts', 1]]);
    expect((await open(book([text(0x8027)]))).warnings).to.deep.equal([]);
  });

  it('a text file', async () => {
    const columns = [[0, 0], [1, 5], [2, 9], [3, 12], [4, 20], [5, 21], [6, 22], [7, 23], [8, 24], [9, 25]];
    const text = {flags: 0x11, row: 4, delimiters: 0x7c7a, decimal: ',', thousands: '.', columns, name: 'C:\\a & b.txt'};
    const all = cat(qsi('Sales'), source(6, {}), tag('Sales'), extra(6, {has: 1}), old(0x805, file(text)));
    const {parts, warnings} = await open(book([all]));
    expect(warnings).to.deep.equal([]);
    expect(inside(connectionsOf(parts)[0])).to.equal(
      '<textPr fileType="mac" firstRow="4" sourceFile="C:\\a &amp; b.txt" delimited="0" decimal="," thousands="." tab="0" ' +
        'space="1" semicolon="1" consecutive="1" qualifier="singleQuote" delimiter="|"><textFields count="10"><textField/>' +
        '<textField type="text" position="5"/><textField type="MDY" position="9"/><textField type="DMY" position="12"/>' +
        '<textField type="YMD" position="20"/><textField type="MYD" position="21"/><textField type="DYM" position="22"/>' +
        '<textField type="YDM" position="23"/><textField type="skip" position="24"/><textField type="EMD" position="25"/>' +
        '</textFields></textPr>'
    );
  });

  it('OLE DB, and what Excel 2002 says of the source', async () => {
    const all = cat(
      qsi('Sales'),
      source(5, {command: ['Orders'], bits: 0x80}),
      tag('Sales'),
      extra(5, {flags: 1, options: 3, ole: 2}),
      oleText(0, 'Provider=x;', 'Password=y'),
      oleText(1, 'Provider=x;'),
      more([5, 0], u32(5), u16(0), text16('Sales')),
      longer([6, 5], 8, 'C:\\a.mdb'),
      longer([6, 6], 8, 'C:\\a.odc'),
      more([6, 7], u32(1), u16(0)),
      more([5, 255], u32(0), u16(0)),
      // of a class that is not open
      longer([6, 5], 1, 'z')
    );
    const {parts, warnings} = await open(book([all]));
    expect(warnings).to.deep.equal([]);
    expect(connectionsOf(parts)).to.deep.equal([
      '<connection id="1" sourceFile="C:\\a.mdb" odcFile="C:\\a.odc" keepAlive="1" name="Sales" type="5" reconnectionMethod="2" ' +
        'refreshedVersion="3" savePassword="1" background="1" saveData="1">' +
        '<dbPr connection="Provider=x;Password=y" command="Orders" commandType="3"/></connection>',
    ]);
  });

  describe('what Excel 2007 says of the connections', () => {
    it('one that a query uses', async () => {
      const known = connection(1, {
        bits: 0x1ea,
        reconnect: 2,
        credentials: 2,
        texts: ['', 'C:\\my.odc', 'My connection', 'About it', 'me'],
        data: long(''),
        command: ['SELECT a FROM b'],
        target: query('sheet1!SALES'),
      });
      const {parts, warnings} = await open(book([database()], {connections: [known]}));
      expect(warnings).to.deep.equal([]);
      expect(connectionsOf(parts)).to.deep.equal([
        '<connection id="1" odcFile="C:\\my.odc" name="My connection" description="About it" type="1" reconnectionMethod="3" ' +
          'refreshedVersion="3" deleted="1" onlyUseConnectionFile="1" background="1" refreshOnLoad="1" saveData="1" ' +
          'credentials="stored" singleSignOnId="me"><dbPr connection="DSN=mine;UID=me" command="SELECT a FROM b"/></connection>',
      ]);
    });

    it('those that nothing uses', async () => {
      const ask = cat(long('Who'), u16(0, 12, 0), long('Who?'));
      const values = [
        cat(long('A'), u16(1, 8, 0, 1), f64(2)),
        cat(long('B'), u16(1, 12, 0, 2), u32(0, 0), long('b')),
        cat(long('C'), u16(1, 0, 0, 4), u8(1, 0, 0, 0), u32(0)),
        cat(long('D'), u16(1, 4, 0, 0x800), u32(-3, 0)),
      ];
      const connections = [
        connection(1, {bits: 0x10, params: [ask, ...values], texts: ['', '', 'First'], data: long('DSN=', 'mine'), command: ['SELECT ', '1'], saved: ['SELECT 2']}),
        connection(5, {
          bits: 0x11,
          options: 0x3f9,
          texts: ['C:\\a.mdb', '', 'Second'],
          data: cat(u32(500), u16(2, 0, 2, 0, 0, 0), long('Provider=x'), long('cube.cub')),
          command: ['Sales'],
        }),
        connection(4, {bits: 0x12, state: 0x86, look: 3, texts: ['', '', 'Third', '', '', '2'], data: cat(longs('http://a'), longs()), page: ['http://b']}),
        connection(6, {bits: 0x10, texts: ['', '', 'Fourth'], data: cat(u16(0x805, 0), file({flags: 7, row: 1, delimiters: 1, name: 'a.txt'}))}),
        connection(7, {bits: 0x10, texts: ['', '', 'first']}),
      ];
      const {parts, warnings} = await open(book([], {names: [], connections}));
      expect(warnings).to.deep.equal([]);
      const rest = 'refreshedVersion="4" minRefreshableVersion="1"';
      expect(connectionsOf(parts)).to.deep.equal([
        `<connection id="1" name="First" type="1" ${rest}><dbPr connection="DSN=mine" command="SELECT 1" serverCommand="SELECT 2"/>` +
          '<parameters count="5"><parameter name="Who" sqlType="12" prompt="Who?"/><parameter name="A" sqlType="8" parameterType="value" double="2"/>' +
          '<parameter name="B" sqlType="12" parameterType="value" string="b"/><parameter name="C" parameterType="value" boolean="1"/>' +
          '<parameter name="D" sqlType="4" parameterType="value" integer="-3"/></parameters></connection>',
        `<connection id="2" sourceFile="C:\\a.mdb" name="Second" type="5" ${rest} savePassword="1"><dbPr connection="Provider=x" command="Sales" commandType="1"/>` +
          '<olapPr local="1" localConnection="cube.cub" localRefresh="0" sendLocale="1" rowDrillCount="500"/></connection>',
        `<connection id="3" name="Third" type="4" ${rest} new="1"><webPr xml="1" sourceData="1" url="http://a" htmlTables="1" htmlFormat="all" editPage="http://b">` +
          '<tables count="1"><x v="2"/></tables></webPr></connection>',
        `<connection id="4" name="Fourth" type="6" ${rest}><textPr prompt="0" sourceFile="a.txt" decimal="." thousands=","><textFields count="1"><textField/></textFields></textPr></connection>`,
        `<connection id="5" name="first (2)" type="7" ${rest}/>`,
      ]);
    });

    it('one that is damaged, and those of a pivot table or of a query that is damaged', async () => {
      const good = connection(4, {texts: ['', '', 'Page'], data: cat(longs('http://a'), longs()), target: query('Sheet1!Gone')});
      const connections = [
        good.subarray(0, 4),
        connection(5, {data: cat(u32(1000), u16(0, 0, 0, 0, 0, 0)), target: u8(2, 1, 0)}),
        connection(1, {data: long(''), command: ['SELECT 1'], target: query('Sheet1!Gone')}),
        good,
      ];
      connections[0] = record(0x876, good.subarray(4, 60));
      const {parts, warnings} = await open(book([], {names: [], connections}));
      expect(warnings).to.deep.equal([['connections', 2]]);
      expect(connectionsOf(parts).map(xml => attributesOf(xml, 'connection').name)).to.deep.equal(['Page']);
    });
  });

  it('two connections with the same name have two names', async () => {
    const sheets = ['One', 'Two', 'Three'].map(name => ({name, records: [...CELLS, database('External Data-1')]}));
    const after = [...LINKS, ...[1, 2, 3].map(sheet => nameOf('External_Data_1', sheet))];
    const {parts, warnings} = await open(X.container({Workbook: X.stream({sheets, after})}));
    expect(warnings).to.deep.equal([]);
    expect(connectionsOf(parts).map(xml => attributesOf(xml, 'connection').name)).to.deep.equal([
      'External Data-1',
      'External Data-1 (2)',
      'External Data-1 (3)',
    ]);
    [1, 2, 3].forEach(i => {
      const [, name] = /Target="\.\.\/(queryTables\/queryTable\d\.xml)"/.exec(parts[`xl/worksheets/_rels/sheet${i}.xml.rels`]);
      expect(attributesOf(parts[`xl/${name}`], 'queryTable')).to.include({name: 'External Data-1', connectionId: String(i)});
    });
  });

  describe('the last answer', () => {
    const FIELDS = [
      [2, 1, 'a'],
      [1 << 11, 2, ''],
      [1 | (1 << 16), 5, ''],
      [1 << 16, 3, 'c'],
    ];
    const refreshOf = parts => (/<queryTableRefresh.*<\/queryTableRefresh>/.exec(parts['xl/queryTables/queryTable1.xml']) || [])[0];

    it('its columns, and those that the user took away', async () => {
      const last = answer({range: [0, 2, 0, 2], flags: (1 << 23) | (11 << 26), left: 1, right: 2, deleted: ['d', 'e & f']}, FIELDS);
      const {parts, warnings} = await open(book([database(), last]));
      expect(warnings).to.deep.equal([]);
      expect(refreshOf(parts)).to.equal(
        '<queryTableRefresh preserveSortFilterLayout="0" fieldIdWrapped="1" headersInLastRefresh="0" minimumVersion="2" nextId="9" ' +
          'unboundColumnsLeft="1" unboundColumnsRight="2"><queryTableFields count="4"><queryTableField id="1" name="a" fillFormulas="1"/>' +
          '<queryTableField id="2" rowNumbers="1"/><queryTableField id="5" dataBound="0"/><queryTableField id="3" name="c" clipped="1"/></queryTableFields>' +
          '<queryTableDeletedFields count="2"><deletedField name="d"/><deletedField name="e &amp; f"/></queryTableDeletedFields></queryTableRefresh>'
      );
    });

    it('from Excel 2002, without a table', async () => {
      const last = cat(
        record(0x806, u16(0x806, 1, 0, 2, 0, 2, 24, 8), u32(0x02000007, 0, 1, 1, 5), u16(0, 0), text16('gone')),
        old(0x807, u32(0, 1), text16('a'))
      );
      const {parts, warnings} = await open(book([database(), last]));
      expect(warnings).to.deep.equal([]);
      expect(refreshOf(parts)).to.equal(
        '<queryTableRefresh nextId="5"><queryTableFields count="1"><queryTableField id="1" name="a"/></queryTableFields>' +
          '<queryTableDeletedFields count="1"><deletedField name="gone"/></queryTableDeletedFields></queryTableRefresh>'
      );
    });

    it('its order, as Excel 2003 and as Excel 2007 say it', async () => {
      const fields = [[(2 << 3) | 4, 1, 'a'], [0, 2, 'b'], [1 << 3, 3, 'c']];
      const range = [0, 2, 0, 2];
      const {parts, warnings} = await open(book([database(), answer({range, flags: 0x02300007}, fields)]));
      expect(warnings).to.deep.equal([]);
      expect(refreshOf(parts)).to.include(
        '</queryTableFields><sortState caseSensitive="1" ref="A2:C3"><sortCondition ref="C2:C3"/><sortCondition descending="1" ref="A2:A3"/></sortState>'
      );
      const sort = record(0x895, u16(0x895, 0), u32(0, 0), u16(3 << 3), u32(0, 2, 0, 2, 1, 0));
      const condition = record(0x87f, u16(0x87f, 0), u32(0, 0), u16(1), u32(1, 2, 1, 1), u32(0xffffffff, 0, 0));
      const again = await open(book([database(), answer({range, flags: 0x02300007}, fields), sort, condition]));
      expect(again.warnings).to.deep.equal([]);
      expect(refreshOf(again.parts)).to.include('<sortState ref="A2:C3"><sortCondition descending="1" ref="B2:B3"/></sortState>');
    });
  });

  describe('some are damaged, and the rest of the file is there', () => {
    const isLost = async (records, expected, options) => {
      const {workbook, parts, warnings} = await open(book(records, options));
      expect(warnings).to.deep.equal(expected);
      expect(workbook.worksheets[0].getCell('B2').value).to.equal(3);
      return parts;
    };

    it('one without a source, or with a source that is cut', async () => {
      await isLost([qsi('Sales')], [['queryTables', 1]]);
      const cut = bytes => {
        const size = Math.min(5, bytes.readUInt16LE(2) - 1);
        return cat(bytes.subarray(0, 2), u16(size), bytes.subarray(4, 4 + size));
      };
      const parts = [
        qsi('Sales'),
        record(0xdc, u16(1 | 8 | 16, 1, 1, 0, 0, 1)),
        sx('SELECT 1'),
        sx('DSN=x'),
        sx('p'),
        record(0xdc, u16(0, 1, 1, 0), f64(1)),
        tag('Sales'),
        extra(1),
        answer({range: [0, 2, 0, 2]}, []),
        old(0x807, u32(0, 1, 0), text16('a')),
        old(0x807, u32(0, 2, 0), text16('b')),
      ];
      const {warnings, parts: all} = await open(book(parts));
      expect(warnings).to.deep.equal([]);
      expect(all['xl/queryTables/queryTable1.xml']).to.include('name="b"');
      for (let i = 0; i < parts.length; i++) {
        const now = parts.map((part, k) => (k === i ? cut(part) : part));
        const saved = await isLost(now, [[i < 5 ? 'queryTables' : 'queryParts', 1]]);
        // the rest is worth less than the source
        if (i > 4) expect(saved['xl/connections.xml']).to.include('<dbPr connection="DSN=x" command="SELECT 1"/>');
        if (i > 7) expect(saved['xl/queryTables/queryTable1.xml']).not.to.include('queryTableRefresh');
      }
    });

    it('a text that is not complete', async () => {
      await isLost([qsi('Sales'), record(0xdc, u16(1 | 8 | 16, 0, 2, 0, 0, 1)), sx('SELECT 1'), sx('DSN=x')], [['queryTables', 1]]);
    });

    it('bytes that nobody knows, after those of the last answer', async () => {
      const longerBy = bytes => cat(bytes.subarray(0, 2), u16(bytes.length - 2), bytes.subarray(4), u16(7));
      const last = [answer({range: [0, 2, 0, 2]}, []), answer({range: [0, 2, 0, 2], deleted: ['z']}, [])];
      for (const start of last) {
        const parts = await isLost([database(), longerBy(start), longerBy(old(0x807, u32(0, 1, 0), text16('a')))], []);
        expect(parts['xl/queryTables/queryTable1.xml']).to.include('<queryTableField id="1" name="a"/>');
      }
    });

    it('what Excel 2002 says of the source', async () => {
      const wrong = cat(more([5, 0], u32(5), u16(0), text16('Sales')), more([6, 6], u32(8), u16(0), u16(8)));
      await isLost([database(), wrong], [['queryParts', 1]]);
    });

    it('those of Excel 5.0 and 95', async () => {
      const {warnings} = await open(X.file([qsi('Sales')], {version: 0x500, globals: []}));
      expect(warnings).to.deep.equal([['queryTables', 1]]);
    });

    it('its range has no name', async () => {
      const parts = await isLost([database('Other')], [['queryParts', 1]]);
      expect(parts['xl/connections.xml']).to.include('name="Other"');
      expect(Object.keys(parts).filter(name => /queryTable/.test(name))).to.deep.equal([]);
    });

    it('two with the same name', async () => {
      const parts = await isLost([database(), database()], [['queryParts', 1]]);
      expect(connectionsOf(parts)).to.have.length(1);
    });

    it('a list of tables that is not known', async () => {
      const page = cat(qsi('Sales'), source(4, {url: ['http://a']}), tag('Sales'), extra(4, {has: 2}), old(0x804, text16('"a"b')));
      await isLost([page], [['queryParts', 1]]);
    });

    it('it says that it has much more than it has', async () => {
      const big = record(0xdc, u16(1 | 8 | 16 | 32, 0xffff, 0xffff, 0xffff, 0xffff, 0xffff));
      await isLost([qsi('Sales'), big, sx('SELECT 1'), tag('Sales'), old(0x803, Buffer.alloc(22), u16(0xffff))], [['queryTables', 1]]);
      const text = cat(qsi('Sales'), source(6, {}), extra(6, {has: 1}), old(0x805, u16(0, 0), u32(1, 1, 0xffffffff), u8(46, 44)));
      await isLost([text], [['queryParts', 1]]);
      const last = record(0x806, u16(0x806, 1, 0, 2, 0, 2, 28, 12), u32(0, 0, 0xffffffff, 0xffffffff, 1), u16(0, 0));
      await isLost([database(), last], [['queryParts', 1]]);
      const connections = [old(0x876, u16(1, 0, 0xffff, 0, 0, 0), Buffer.alloc(13), u32(0, 0, 0, 0, 0), u32(0x7fffffff), u16(0), u8(0))];
      await isLost([], [['connections', 1]], {connections});
    });

    it('the records of a pivot table are not those of a query', async () => {
      const pivot = cat(tag('Pivot', {pivot: 1}), extra(5, {ole: 1, options: 1}), oleText(0, 'Provider=x'));
      const parts = await isLost([database(), pivot], []);
      expect(inside(connectionsOf(parts)[0])).to.equal('<dbPr connection="DSN=mine;UID=me" command="SELECT a FROM b"/>');
      expect(attributesOf(parts['xl/connections.xml'], 'connection')).to.include({type: '1'});
    });
  });

  it('a sheet that is gone takes its query with it', async () => {
    const sheets = ['One', 'Two'].map(name => ({name, records: [...CELLS, database(name)]}));
    const after = [...LINKS, nameOf('One', 1), nameOf('Two', 2)];
    const {parts} = await open(X.container({Workbook: X.stream({sheets, after})}), workbook => workbook.removeWorksheet(1));
    const queries = Object.keys(parts).filter(name => /queryTables\/[^_]/.test(name));
    expect(queries).to.have.length(1);
    expect(attributesOf(parts[queries[0]], 'queryTable').name).to.equal('Two');
  });
});
