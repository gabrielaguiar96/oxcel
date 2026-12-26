// What is kept from a file goes with the rows and columns once, and with the rest of the sheet: a filter
// and its criteria, a chart and its cells. If only empty cells move, all of it stays
const fs = require('fs');
const path = require('path');
const {loadAll, load, write, replace} = require('./kept');
const {build, rels, drawing, anchor, chartFrame, chart, shape, types} = require('./package');
const {random} = require('./random-sheet');

const {engine} = verquire('engine');

const allOf = (text, pattern) => [...(text || '').matchAll(pattern)].map(([, value]) => value);

// all the places that the file has for the sheet 'Data' of everything.js
const placesOf = async workbook => {
  const file = await write(workbook);
  const sheet = file.text(file.sheets.find(({name}) => name === 'Data').part);
  const textsOf = pattern => file.names.filter(name => pattern.test(name)).map(name => file.text(name));
  // the range, and each column that has a criterion
  const criteria = text =>
    allOf(text, /(<autoFilter[^>]*\/>|<autoFilter.*?<\/autoFilter>)/g).flatMap(xml => [
      ...allOf(xml, / ref="([^"]*)"/g),
      ...allOf(xml, /(<filterColumn [^>]*[^/]>)/g).map(column => / colId="(\d+)"/.exec(column)[1]),
      ...allOf(xml, / val="([^"]*)"/g),
    ]);
  const [table] = textsOf(/^xl\/tables\/table\d+\.xml$/);
  return {
    filter: criteria(sheet),
    sort: allOf(sheet, /<sort\w+ [^>]*?ref="([^"]*)"/g),
    sparklines: [...allOf(sheet, /<x14:sparkline><xm:f>([^<]*)/g), ...allOf(sheet, /<\/xm:f><xm:sqref>([^<]*)<\/xm:sqref><\/x14:sparkline>/g)],
    errors: allOf(sheet, /<ignoredError sqref="([^"]*)"/g),
    errors14: allOf(sheet, /<x14:ignoredError [^>]*><xm:sqref>([^<]*)/g),
    protected: allOf(sheet, /<protectedRange sqref="([^"]*)"/g),
    watches: allOf(sheet, /<cellWatch r="([^"]*)"/g),
    scenario: allOf(sheet, /<inputCells r="([^"]*)"/g),
    breaks: allOf(sheet, /<brk id="(\d+)"/g),
    table: [...allOf(table, /<table [^>]*? ref="([^"]*)"/g), ...criteria(table), ...allOf(table, /<tableColumn [^>]*?name="([^"]*)"/g)],
    tableSort: allOf(table, /<sort\w+ [^>]*?ref="([^"]*)"/g),
    charts: textsOf(/^xl\/charts\/chart(?:Ex)?\d+\.xml$/).map(xml => allOf(xml, /<cx?:f>([^<]*)/g)),
    pivot: textsOf(/pivotCacheDefinition\d+\.xml$/).flatMap(xml => allOf(xml, /<worksheetSource [^>]*?ref="([^"]*)"/g)),
    rules: allOf(sheet, /<conditionalFormatting sqref="([^"]*)"/g),
    drawings: textsOf(/^xl\/drawings\/drawing\d+\.xml$/).map(xml => allOf(xml, /<xdr:(?:row|col)>(\d+)/g).map(Number)),
  };
};

// a criterion in the second column of the table
const read = () =>
  loadAll(parts => replace(parts, 'xl/tables/table1.xml', '<filterColumn colId="0">', '<filterColumn colId="1">'));

describe('what is kept from a file', function() {
  this.timeout(20000);

  const changes = {
    'a new row': [
      worksheet => worksheet.insertRow(3, []),
      {
        filter: ['J1:K5', '0', 'a'],
        sort: ['J2:K5', 'J2:J5'],
        sparklines: ['Data!A2:C2', 'Data!A4:C4', 'F2', 'F4'],
        errors: ['A2:A5'],
        protected: ['A2:B5'],
        table: ['A1:D5', 'A1:D5', '1', 'North', 'Region', 'Day', 'Total', 'Double'],
        tableSort: ['A2:D5', 'C2:C5'],
        pivot: ['A1:D5'],
        rules: ['A2:A5'],
      },
    ],
    'a row that goes away': [
      worksheet => worksheet.spliceRows(3, 1),
      {
        filter: ['J1:K3', '0', 'a'],
        sort: ['J2:K3', 'J2:J3'],
        sparklines: ['Data!A2:C2', 'F2'],
        errors: ['A2:A3'],
        protected: ['A2:B3'],
        table: ['A1:D3', 'A1:D3', '1', 'North', 'Region', 'Day', 'Total', 'Double'],
        tableSort: ['A2:D3', 'C2:C3'],
        pivot: ['A1:D3'],
        rules: ['A2:A3'],
      },
    ],
    'a new column': [
      worksheet => worksheet.spliceColumns(2, 0, []),
      {
        filter: ['K1:L4', '0', 'a'],
        sort: ['K2:L4', 'K2:K4'],
        sparklines: ['Data!A2:D2', 'Data!A3:D3', 'G2', 'G3'],
        errors14: ['I2'],
        protected: ['A2:C4'],
        watches: ['D2'],
        scenario: ['D2'],
        breaks: ['4'],
        table: ['A1:E4', 'A1:E4', '2', 'North', 'Region', 'Column1', 'Day', 'Total', 'Double'],
        tableSort: ['A2:E4', 'D2:D4'],
        pivot: ['A1:E4'],
      },
    ],
    'a column that goes away': [
      worksheet => worksheet.spliceColumns(1, 1),
      {
        filter: ['I1:J4', '0', 'a'],
        sort: ['I2:J4', 'I2:I4'],
        sparklines: ['Data!A2:B2', 'Data!A3:B3', 'E2', 'E3'],
        errors: [],
        errors14: ['G2'],
        protected: ['A2:A4'],
        watches: ['B2'],
        scenario: ['B2'],
        breaks: ['2'],
        table: ['A1:C4', 'A1:C4', '0', 'North', 'Day', 'Total', 'Double'],
        tableSort: ['A2:C4', 'B2:B4'],
        pivot: ['A1:C4'],
        rules: [],
      },
    ],
  };
  Object.keys(changes).forEach(name => {
    it(`goes once with ${name}`, async () => {
      const [change, after] = changes[name];
      const workbook = await read();
      const {drawings: _, ...before} = await placesOf(workbook);
      change(workbook.getWorksheet('Data'));
      // and a second file is the same
      for (let i = 0; i < 2; i++) {
        // eslint-disable-next-line no-await-in-loop
        const {drawings: __, ...now} = await placesOf(workbook);
        expect(now).to.deep.equal({...before, ...after});
      }
      expect(workbook.warnings.map(({feature}) => feature)).not.to.include('filters');
    });
  });

  it('stays if only empty cells move, or if a row gets other values', async () => {
    const rows = [['x', 1, 2, 3], ['y', 4, 5, 6], ['z', 7, 8, 9]];
    const ways = [
      worksheet => worksheet.spliceRows(2, worksheet.rowCount),
      worksheet => {
        worksheet.spliceRows(2, worksheet.rowCount);
        worksheet.addRows(rows);
      },
      worksheet => {
        worksheet.spliceRows(2, worksheet.rowCount);
        worksheet.insertRows(2, rows);
      },
      worksheet => {
        worksheet.spliceRows(2, worksheet.rowCount);
        rows.forEach((row, i) => worksheet.insertRow(2 + i, row));
      },
      worksheet => worksheet.spliceColumns(2, worksheet.columnCount),
      worksheet => {
        worksheet.spliceColumns(3, worksheet.columnCount);
        worksheet.spliceColumns(3, 0, ['Total', 1, 2, 3], ['Double', 2, 4, 6]);
      },
      worksheet => rows.forEach((row, i) => worksheet.spliceRows(2 + i, 1, row)),
    ];
    const before = await placesOf(await read());
    for (const way of ways) {
      // eslint-disable-next-line no-await-in-loop
      const workbook = await read();
      way(workbook.getWorksheet('Data'));
      // eslint-disable-next-line no-await-in-loop
      expect(await placesOf(workbook), `${way}`).to.deep.equal(before);
    }
  });

  it('has a filter with its criteria after any change', async () => {
    const next = random(7);
    const int = max => Math.floor(next() * max);
    for (let i = 0; i < 25; i++) {
      // eslint-disable-next-line no-await-in-loop
      const workbook = await read();
      const worksheet = workbook.getWorksheet('Data');
      for (let row = 1; row <= 30; row++) worksheet.getCell(row, 16).value = row;
      const done = [];
      for (let k = 0; k < 6; k++) {
        const [what, start, count, more] = [int(4), 2 + int(5), int(2), int(3)];
        done.push([what, start, count, more]);
        if (what === 0) worksheet.spliceRows(start + 3, count, ...Array(more).fill([]));
        else if (what === 1) worksheet.spliceColumns(start + 3, count, ...Array(more).fill([]));
        else if (what === 2) worksheet.duplicateRow(start, 1 + more, true);
        else worksheet.insertRow(start, []);
      }
      const ref = worksheet.autoFilter;
      // eslint-disable-next-line no-await-in-loop
      const {filter} = await placesOf(workbook);
      if (ref) expect(filter[0], JSON.stringify(done)).to.equal(ref);
      // the first column of the filter is never the one that goes away here, or the filter is not there
      expect(workbook.warnings.map(({feature}) => feature), JSON.stringify(done)).not.to.include('filters');
    }
  });

  it('has links and notes that go away with their cells, also at the end of the sheet', async () => {
    const workbook = await read();
    const worksheet = workbook.getWorksheet('Data');
    const linksOf = async () => {
      const file = await write(workbook);
      return allOf(file.text(file.sheets.find(({name}) => name === 'Data').part), /<hyperlink [^>]*?ref="([^"]*)"/g);
    };
    worksheet.getCell('B4').value = {text: 'site', hyperlink: 'https://example.com/'};
    const own = await load(await workbook.xlsx.writeBuffer());
    const sheet = own.getWorksheet('Data');
    expect(await linksOf()).to.include('B4');
    sheet.spliceRows(2, sheet.rowCount);
    sheet.addRows([['x', 1], ['y', 2], ['z', 3]]);
    const file = await write(own);
    const text = file.text(file.sheets.find(({name}) => name === 'Data').part);
    expect(allOf(text, /<hyperlink [^>]*?ref="([^"]*)"/g)).to.deep.equal([]);
    expect(allOf(text, / (?:cm|vm)="(\d+)"/g)).to.deep.equal([]);
    expect(file.names.filter(name => /comments/i.test(name))).to.deep.equal([]);
  });
});

describe('a chart of a template', function() {
  this.timeout(20000);

  const template = async () =>
    load(
      await build({
        sheets: [{name: 'Data', drawing: '../drawings/drawing1.xml'}, {name: 'Report', drawing: '../drawings/drawing2.xml'}],
        parts: {
          'xl/drawings/drawing1.xml': [drawing(anchor([3, 5], chartFrame(2, 'rId1'))), types.drawing],
          'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['chart', '../charts/chart1.xml']}),
          'xl/drawings/drawing2.xml': [drawing(anchor([3, 5], chartFrame(2, 'rId1'))), types.drawing],
          'xl/drawings/_rels/drawing2.xml.rels': rels({rId1: ['chart', '../charts/chart2.xml']}),
          'xl/charts/chart1.xml': [chart(), types.chart],
          'xl/charts/chart2.xml': [chart(), types.chart],
        },
      })
    );
  const fill = [['a', 5], ['b', 6], ['c', 7]];
  const RANGES = ['Data!$B$1', 'Data!$A$2:$A$4', 'Data!$B$2:$B$4'];

  it('shows the same cells after the sheet is emptied and filled again', async () => {
    const before = await placesOf(await template());
    expect(before.charts).to.deep.equal([RANGES, RANGES]);
    const ways = [
      worksheet => worksheet.addRows(fill),
      worksheet => worksheet.insertRows(2, fill),
      worksheet => fill.forEach((row, i) => worksheet.insertRow(2 + i, row)),
      () => {},
    ];
    for (const way of ways) {
      for (const moveFormulas of [false, true]) {
        // eslint-disable-next-line no-await-in-loop
        const workbook = await template();
        workbook.moveFormulas = moveFormulas;
        const worksheet = workbook.getWorksheet('Data');
        worksheet.addRows(fill);
        worksheet.spliceRows(2, worksheet.rowCount);
        way(worksheet);
        // eslint-disable-next-line no-await-in-loop
        const {charts, drawings} = await placesOf(workbook);
        expect({charts, drawings}, `${way}`).to.deep.equal({charts: before.charts, drawings: before.drawings});
      }
    }
  });

  it('follows its cells once if they move', async () => {
    const workbook = await template();
    const worksheet = workbook.getWorksheet('Data');
    worksheet.spliceRows(1, worksheet.rowCount, ['', 'n'], ...fill);
    const [first, second] = (await placesOf(workbook)).drawings;
    worksheet.insertRow(3, ['new', 1]);
    worksheet.spliceColumns(1, 0, []);
    const {charts, drawings} = await placesOf(workbook);
    const moved = ['Data!$C$1', 'Data!$B$2:$B$5', 'Data!$C$2:$C$5'];
    expect(charts).to.deep.equal([moved, moved]);
    // [column, row, column, row]. The other sheet has not changed
    expect(drawings).to.deep.equal([first.map(place => place + 1), second]);
  });

  it('of an .xls is the same', async function() {
    if (!engine || engine.name !== 'rust') this.skip();
    const read_ = () => load(fs.readFileSync(path.join(__dirname, 'data/xls/charts.xls')));
    const before = await placesOf(await read_());
    const workbook = await read_();
    const worksheet = workbook.getWorksheet('Data');
    const rows = worksheet.getSheetValues().slice(2).map(row => row.slice(1));
    worksheet.spliceRows(2, worksheet.rowCount);
    expect((await placesOf(workbook)).charts).to.deep.equal(before.charts);
    worksheet.insertRows(2, rows);
    const {charts, drawings} = await placesOf(workbook);
    expect(charts).to.deep.equal(before.charts);
    expect(charts.flat().length).to.be.greaterThan(10);
    expect(drawings).to.deep.equal(before.drawings);
    // the first row is pushed now
    worksheet.insertRow(1, ['title']);
    const down = text => text.replace(/\$(\d+)/g, (_all, row) => `$${Number(row) + 1}`);
    expect((await placesOf(workbook)).charts).to.deep.equal(before.charts.map(list => list.map(down)));
  });
});

describe('a chart or a shape of a file', function() {
  this.timeout(20000);

  const from = '<xdr:from><xdr:col>3</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:from>';
  const to = '<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:to>';
  const ext = '<xdr:ext cx="100" cy="100"/>';
  const wrap = (name, attributes, place, content) => `<xdr:${name}${attributes}>${place}${content}<xdr:clientData/></xdr:${name}>`;
  // two of each kind: a chart and a shape
  const KINDS = [
    ['twoCellAnchor', '', from + to],
    ['twoCellAnchor', ' editAs="twoCell"', from + to],
    ['twoCellAnchor', ' editAs="oneCell"', from + to],
    ['twoCellAnchor', ' editAs="absolute"', from + to],
    ['oneCellAnchor', '', from + ext],
    ['absoluteAnchor', '', `<xdr:pos x="5" y="5"/>${ext}`],
  ];
  const file = async () => {
    const anchors = KINDS.map((kind, i) => wrap(...kind, i % 2 ? shape(i + 2, `Shape ${i}`, 'text') : chartFrame(i + 2, `rId${i + 1}`)));
    const charts = [0, 2, 4];
    return load(
      await build({
        sheets: [{name: 'Data', drawing: '../drawings/drawing1.xml'}],
        parts: {
          'xl/drawings/drawing1.xml': [drawing(anchors.join('')), types.drawing],
          'xl/drawings/_rels/drawing1.xml.rels': rels(
            Object.fromEntries(charts.map(i => [`rId${i + 1}`, ['chart', `../charts/chart${i + 1}.xml`]]))
          ),
          ...Object.fromEntries(charts.map(i => [`xl/charts/chart${i + 1}.xml`, [chart(), types.chart]])),
        },
      })
    );
  };
  // [column, row, column, row] of each one
  const read_ = async (workbook, name = 'Data') => {
    const text = await write(workbook);
    const xml = text.text(text.drawingOf(name));
    return allOf(xml, /(<xdr:(?:twoCell|oneCell|absolute)Anchor.*?<\/xdr:(?:twoCell|oneCell|absolute)Anchor>)/g).map(one =>
      allOf(one, /<xdr:(?:row|col)>(\d+)/g).map(Number)
    );
  };
  const START = [[3, 5, 8, 9], [3, 5, 8, 9], [3, 5, 8, 9], [3, 5, 8, 9], [3, 5], []];
  const content = worksheet => {
    worksheet.getCell('Z40').value = 'end';
  };

  it('goes as its anchor says', async () => {
    const cases = [
      [worksheet => worksheet.insertRow(2, []), [3, 6, 8, 10], [3, 6, 8, 10], [3, 5, 8, 9], [3, 6]],
      [worksheet => worksheet.insertRow(8, []), [3, 5, 8, 10], [3, 5, 8, 9], [3, 5, 8, 9], [3, 5]],
      [worksheet => worksheet.insertRow(12, []), [3, 5, 8, 9], [3, 5, 8, 9], [3, 5, 8, 9], [3, 5]],
      [worksheet => worksheet.spliceRows(2, 2), [3, 3, 8, 7], [3, 3, 8, 7], [3, 5, 8, 9], [3, 3]],
      [worksheet => worksheet.spliceRows(7, 2), [3, 5, 8, 7], [3, 5, 8, 9], [3, 5, 8, 9], [3, 5]],
      [worksheet => worksheet.spliceColumns(1, 0, []), [4, 5, 9, 9], [4, 5, 9, 9], [3, 5, 8, 9], [4, 5]],
      [worksheet => worksheet.spliceColumns(6, 0, []), [3, 5, 9, 9], [3, 5, 8, 9], [3, 5, 8, 9], [3, 5]],
      [worksheet => worksheet.spliceColumns(6, 1), [3, 5, 7, 9], [3, 5, 8, 9], [3, 5, 8, 9], [3, 5]],
      // it ends where the first new column starts
      [worksheet => worksheet.spliceColumns(9, 0, []), [3, 5, 8, 9], [3, 5, 8, 9], [3, 5, 8, 9], [3, 5]],
      // two changes, and nothing below
      [
        worksheet => {
          worksheet.spliceRows(1, 1);
          worksheet.insertRow(1, []);
          worksheet.insertRow(7, []);
          worksheet.spliceRows(41, 1);
          worksheet.spliceRows(30, 5);
        },
        [3, 5, 8, 10],
        [3, 5, 8, 9],
        [3, 5, 8, 9],
        [3, 5],
      ],
    ];
    expect(await read_(await file())).to.deep.equal(START);
    for (const [change, twoCell, oneCell, absolute, sized] of cases) {
      // eslint-disable-next-line no-await-in-loop
      const workbook = await file();
      const worksheet = workbook.getWorksheet('Data');
      content(worksheet);
      change(worksheet);
      const expected = [twoCell, twoCell, oneCell, absolute, sized, []];
      for (let i = 0; i < 2; i++) {
        // eslint-disable-next-line no-await-in-loop
        expect(await read_(workbook), `${change}`).to.deep.equal(expected);
      }
    }
  });

  it('keeps its size and its place if the rows are not all the same', async () => {
    const workbook = await file();
    const worksheet = workbook.getWorksheet('Data');
    content(worksheet);
    worksheet.getRow(1).height = 60;
    worksheet.spliceRows(1, 1);
    // 60 points are 4 rows of 15
    expect(await read_(workbook)).to.deep.equal([[3, 4, 8, 8], [3, 4, 8, 8], [3, 4, 8, 8], [3, 8, 8, 12], [3, 4], []]);
    worksheet.getRow(6).height = 60;
    worksheet.spliceRows(6, 1);
    expect(await read_(workbook)).to.deep.equal([[3, 4, 8, 7], [3, 4, 8, 7], [3, 4, 8, 11], [3, 11, 8, 15], [3, 4], []]);
  });

  it('does not move that of a copy of the sheet, also after JSON', async () => {
    const workbook = await file();
    const worksheet = workbook.getWorksheet('Data');
    content(worksheet);
    worksheet.insertRow(2, []);
    const copy = workbook.addWorksheet('Copy');
    copy.model = {...JSON.parse(JSON.stringify(worksheet.model)), name: 'Copy', id: copy.id};
    worksheet.insertRow(8, []);
    const [twoCell, oneCell] = [[3, 6, 8, 11], [3, 6, 8, 10]];
    expect(await read_(workbook)).to.deep.equal([twoCell, twoCell, oneCell, START[3], [3, 6], []]);
    expect(await read_(workbook, 'Copy')).to.deep.equal([oneCell, oneCell, oneCell, START[3], [3, 6], []]);
  });

  it('that is a button is in one place in all the parts', async () => {
    // columns 9 and 10, and rows 2 to 4
    const placesOfButton = async workbook => {
      const own = await write(workbook);
      const sheet = own.text(own.sheets.find(({name}) => name === 'Data').part);
      const control = /<control shapeId="1026".*?<\/control>/.exec(sheet)[0];
      const numbers = xml => allOf(xml, /<(?:xdr:)?(?:row|col)(?: [^>]*)?>(\d+)/g).map(Number);
      const button = allOf(own.text(own.drawingOf('Data')), /(<xdr:twoCellAnchor.*?<\/xdr:twoCellAnchor>)/g).find(xml => /id="1026"/.test(xml));
      const [vml] = own.names.filter(name => /vmlDrawing/.test(name) && /_x0000_s1026/.test(own.text(name)));
      const box = /id="_x0000_s1026".*?<x:Anchor>([^<]*)/s.exec(own.text(vml))[1].split(',').map(Number);
      return [numbers(control), numbers(button), [0, 2, 4, 6].map(i => box[i])];
    };
    const workbook = await loadAll();
    const start = [8, 1, 9, 3];
    expect(await placesOfButton(workbook)).to.deep.equal([start, start, start]);
    const worksheet = workbook.getWorksheet('Data');
    // it goes with its cells and keeps its size
    worksheet.insertRow(3, []);
    expect(await placesOfButton(workbook)).to.deep.equal([start, start, start]);
    worksheet.insertRow(1, []);
    worksheet.spliceColumns(1, 0, []);
    const now = [9, 2, 10, 4];
    expect(await placesOfButton(workbook)).to.deep.equal([now, now, now]);
  });
});
