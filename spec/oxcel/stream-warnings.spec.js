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

  it('count the cells of a sheet whose formula is in another cell', async () => {
    const {values, warnings} = await read(
      await file(
        '<c r="A1"><f t="shared" ref="A1:C1" si="0">A2+1</f><v>1</v></c><c r="B1"><f t="shared" si="0"/><v>2</v></c>' +
          '<c r="C1" t="str"><f t="shared" si="0"/><v>x</v></c>'
      )
    );
    expect(values).to.deep.equal([{formula: 'A2+1', result: 1}, {formula: '', result: 2}, {formula: '', result: 'x'}]);
    expect(warnings.map(({feature, worksheet, count}) => [feature, worksheet, count])).to.deep.equal([['formulas', 'S', 2]]);
  });
});
