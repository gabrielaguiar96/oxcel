// What `WorkbookReader` says of a file: what the file has and a stream does not give
const {Readable} = require('stream');
const x = require('./package');
const {everything, pack, MAIN, REL, SHEET, ROOT} = require('./everything');

const ExcelJS = verquire('exceljs');
const {HEAD, PNG, rels, types} = x;

const read = async (buffer, options) => {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {styles: 'cache', sharedStrings: 'cache', worksheets: 'emit', ...options});
  const values = [];
  for await (const sheet of reader) for await (const row of sheet) row.eachCell(cell => values.push(cell.value));
  return {values, warnings: reader.warnings};
};
const countsOf = ({warnings}) => Object.fromEntries(warnings.map(({feature, worksheet = '', count}) => [`${worksheet}${worksheet && '!'}${feature}`, count]));

// a file with a sheet of these cells and more parts
const file = (cells, parts = {}) =>
  pack({
    '_rels/.rels': rels({rId1: [`${REL}/officeDocument`, 'xl/workbook.xml']}),
    'xl/workbook.xml': [`${HEAD}<workbook ${ROOT}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`, types.xlsx],
    'xl/_rels/workbook.xml.rels': rels({rId1: ['sheet', 'worksheets/sheet1.xml'], rId2: [`${REL}/styles`, 'styles.xml']}),
    'xl/styles.xml': [`${HEAD}<styleSheet xmlns="${MAIN}"/>`, `${SHEET}styles+xml`],
    'xl/worksheets/sheet1.xml': [
      `${HEAD}<worksheet ${ROOT}><sheetData><row r="1">${cells}</row></sheetData></worksheet>`,
      `${SHEET}worksheet+xml`,
    ],
    ...parts,
  });

describe('the warnings of a stream', () => {
  it('say what the file has and the stream does not give, once for each kind', async () => {
    const {warnings} = await read(await pack(everything()));
    const others = warnings.filter(({feature}) => feature !== 'formulas');
    expect(countsOf({warnings: others})).to.deep.equal({
      charts: 1,
      comments: 1,
      controls: 2,
      images: 4,
      macros: 1,
      pivotTables: 1,
      queryTables: 3,
      ribbon: 1,
      sheets: 2,
      signatures: 1,
      slicers: 3,
      tables: 1,
    });
    others.forEach(({message}) => expect(message).to.match(/ stream/));
    expect(new Set(others.map(({message}) => message)).size).to.equal(others.length);
  });

  it('are the same for any order of the parts, and with parts that have other names', async () => {
    const all = everything();
    const expected = countsOf(await read(await pack(all)));
    const reversed = Object.fromEntries(Object.entries(all).reverse());
    expect(countsOf(await read(await pack(reversed)))).to.deep.equal(expected);

    const chart = await file('<c r="A1"><v>1</v></c>', {'Other/one.xml': all['xl/charts/chart1.xml']});
    expect(countsOf(await read(chart))).to.deep.equal({charts: 1});
    // and what has the name of a chart is none if the file says so
    const none = await file('<c r="A1"><v>1</v></c>', {'xl/charts/chart1.xml': ['<a/>', 'application/xml']});
    expect(countsOf(await read(none))).to.deep.equal({});
  });

  it('are none for a plain file, and for what changes nothing', async () => {
    const {values, warnings} = await read(
      await file('<c r="A1"><f>1+1</f><v>2</v></c>', {
        'docProps/thumbnail.png': PNG,
        'xl/calcChain.xml': [`${HEAD}<calcChain xmlns="${MAIN}"><c r="A1" i="1"/></calcChain>`, `${SHEET}calcChain+xml`],
        'xl/printerSettings/printerSettings1.bin': Buffer.from('a printer'),
        'xl/theme/theme1.xml': '<a/>',
      })
    );
    expect(values).to.deep.equal([{formula: '1+1', result: 2}]);
    expect(warnings).to.deep.equal([]);
  });

  it('speak of the shapes when nothing else needs the drawing', async () => {
    const drawing = [`${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>`, types.drawing];
    const {warnings} = await read(await file('<c r="A1"><v>1</v></c>', {'xl/drawings/drawing1.xml': drawing}));
    expect(warnings.map(({feature, count}) => [feature, count])).to.deep.equal([['shapes', 1]]);
    // nobody looked into it
    expect(warnings[0].message).to.include('if they have some');
    const both = await file('<c r="A1"><v>1</v></c>', {'xl/drawings/drawing1.xml': drawing, 'xl/media/image1.png': PNG});
    expect(countsOf(await read(both))).to.deep.equal({images: 1});
  });

  describe('of shared formulas', () => {
    const SHARED =
      '<c r="A1"><f t="shared" ref="A1:C1" si="0">A2+$B$3</f><v>1</v></c><c r="B1"><f t="shared" si="0"/><v>2</v></c>' +
      '<c r="C1" t="str"><f t="shared" si="0"/><v>x</v></c>';
    const formulasOf = warnings => warnings.map(({feature, worksheet, count}) => [feature, worksheet, count]);

    it('are none if the cell with the text came before', async () => {
      const {values, warnings} = await read(await file(SHARED));
      expect(values).to.deep.equal([
        {formula: 'A2+$B$3', result: 1},
        {formula: 'B2+$B$3', result: 2},
        {formula: 'C2+$B$3', result: 'x'},
      ]);
      expect(warnings).to.deep.equal([]);
    });

    it('count the cells of a sheet without one, or with one that comes later', async () => {
      const {values, warnings} = await read(
        await file(
          '<c r="A1"><f t="shared" si="0"/><v>1</v></c><c r="B1"><f t="shared" ref="B1:C1" si="0">B2</f><v>2</v></c><c r="C1"><f t="shared" si="0"/><v>3</v></c>' +
            // no si at all, and a text of its own
            '<c r="D1"><f t="shared"/><v>4</v></c><c r="E1"><f t="shared" si="7">1+1</f><v>5</v></c>'
        )
      );
      expect(values.map(({formula}) => formula)).to.deep.equal(['', 'B2', 'C2', '', '1+1']);
      expect(formulasOf(warnings)).to.deep.equal([['formulas', 'S', 2]]);
    });

    it('are about each sheet alone', async () => {
      const parts = {
        'xl/workbook.xml': [
          `${HEAD}<workbook ${ROOT}><sheets><sheet name="S" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId3"/></sheets></workbook>`,
          types.xlsx,
        ],
        'xl/_rels/workbook.xml.rels': rels({
          rId1: ['sheet', 'worksheets/sheet1.xml'],
          rId2: [`${REL}/styles`, 'styles.xml'],
          rId3: ['sheet', 'worksheets/sheet2.xml'],
        }),
        'xl/worksheets/sheet2.xml': [
          `${HEAD}<worksheet ${ROOT}><sheetData><row r="1"><c r="A1"><f t="shared" si="0"/><v>1</v></c></row></sheetData></worksheet>`,
          `${SHEET}worksheet+xml`,
        ],
      };
      const {values, warnings} = await read(await file(SHARED, parts));
      expect(values[3]).to.deep.equal({formula: '', result: 1});
      expect(formulasOf(warnings)).to.deep.equal([['formulas', 'Other', 1]]);
    });

    // the same as `load`, for each way in which a cell comes: packed or as XML, also with a link
    it('have the texts of workbook.xlsx.load', async () => {
      const formulas = ['A2', '$A2+A$2', 'SUM(A:B,$3:4)', "'Q1 2024'!A1&amp;\"A1\"", 'Other!B2*Table1[A1]', 'A1048576', ' A2+1 '];
      const rows = [1, 2, 3].map(row => {
        const cells = formulas.map((text, i) => {
          const address = `${'ABCDEFG'[i]}${row}`;
          const f = row === 1 ? `<f t="shared" ref="${address}:${address[0]}3" si="${i}">${text}</f>` : `<f t="shared" si="${i}"/>`;
          const more = `<c r="${'KLMNOPQ'[i]}${row}" t="str">\n  <f t="shared" si="${i}"/>\n  <v>x</v>\n  <extLst/></c>`;
          return [`<c r="${address}">${f}<v>${row}</v></c>`, more];
        });
        return `<row r="${row}">${cells.map(([cell]) => cell).join('')}${cells.map(([, cell]) => cell).join('')}</row>`;
      });
      const sheet = `${HEAD}<worksheet ${ROOT}><sheetData>${rows.join('')}</sheetData></worksheet>`;
      // with a comment no engine reads it
      for (const text of [sheet, sheet.replace('<sheetData>', '<!-- mine --><sheetData>')]) {
        const buffer = await file('', {'xl/worksheets/sheet1.xml': [text, `${SHEET}worksheet+xml`]});
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(buffer);
        const expected = [];
        wb.getWorksheet('S').eachRow(row => row.eachCell(cell => expected.push([cell.address, cell.formula, cell.result])));
        const cells = [];
        const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {});
        for await (const worksheet of reader) {
          for await (const row of worksheet) row.eachCell(cell => cells.push([cell.address, cell.formula, cell.result]));
        }
        expect(cells).to.have.length(42);
        expect(cells).to.deep.equal(expected);
        expect(reader.warnings).to.deep.equal([]);
      }
    });

    it('come if the formula is longer than Excel takes', async () => {
      const cells = long => `<c r="A1"><f t="shared" ref="A1:B1" si="0">${long}</f></c><c r="B1"><f t="shared" si="0"/></c>`;
      const good = await read(await file(cells(`${'A2+'.repeat(3000)}A2`)));
      expect(good.values[1].formula).to.equal(`${'B2+'.repeat(3000)}B2`);
      expect(good.warnings).to.deep.equal([]);
      const {values, warnings} = await read(await file(cells(`${'A2+'.repeat(20000)}A2`)));
      expect(values[1]).to.deep.equal({formula: ''});
      expect(formulasOf(warnings)).to.deep.equal([['formulas', 'S', 1]]);
    });

    it('come if there are too many long ones, and never for short ones', async () => {
      const [short, long] = [100, 500].map(n => `${'A2+'.repeat(n)}A2`);
      const buffer = await file(
        `<c r="A1"><f t="shared" ref="A1:C1" si="0">${short}</f></c><c r="B1"><f t="shared" si="0"/></c>` +
          `<c r="D1"><f t="shared" ref="D1:F1" si="1">${long}</f></c><c r="E1"><f t="shared" si="1"/></c><c r="F1"><f t="shared" si="1"/></c>`
      );
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {});
      // room for one more
      reader._moved.count = 2 ** 30 - long.length;
      const formulas = [];
      for await (const sheet of reader) for await (const row of sheet) row.eachCell(cell => formulas.push(cell.value.formula, cell.value.formula));
      const right = (text, letter) => text.replace(/A/g, letter);
      expect(formulas.filter((text, i) => i % 2)).to.deep.equal([short, right(short, 'B'), long, right(long, 'B'), '']);
      expect(formulas.filter((text, i) => !(i % 2))).to.deep.equal(formulas.filter((text, i) => i % 2));
      expect(formulasOf(reader.warnings)).to.deep.equal([['formulas', 'S', 1]]);
    });

    it('come if more than the memory for them is used', async () => {
      const long = `"${'x'.repeat(8000)}"&amp;`;
      const rows = [`<row r="1">${SHARED}</row>`];
      for (let row = 2; row < 2300; row++) rows.push(`<row r="${row}"><c r="A${row}"><f t="shared" ref="A${row}:B${row % 2 ? row : 1048576}" si="${row}">${long}A1</f></c><c r="B${row}"><f t="shared" si="${row}"/></c></row>`);
      // the first one is gone, but never the last ones
      rows.push('<row r="2300"><c r="A2300"><f t="shared" si="0"/></c></row>');
      const sheet = `${HEAD}<worksheet ${ROOT}><sheetData>${rows.join('')}</sheetData></worksheet>`;
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([await file('', {'xl/worksheets/sheet1.xml': [sheet, `${SHEET}worksheet+xml`]})]), {});
      const ends = [];
      for await (const worksheet of reader) for await (const row of worksheet) if (row.number > 1) ends.push((row.getCell(2).formula || '').slice(-2));
      expect(ends.slice(0, -1).every(end => end === 'B1')).to.equal(true);
      expect(formulasOf(reader.warnings)).to.deep.equal([['formulas', 'S', 1]]);
    });
  });
});
