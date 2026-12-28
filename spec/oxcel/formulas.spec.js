// Formulas with more in the file than their text: dynamic arrays and data tables.
const {load, patch, partOf, fileOf, SHEET} = require('./edit-xml');
const {check} = require('./package');

const ExcelJS = verquire('exceljs');

const METADATA = 'xl/metadata.xml';
const FILTER = '_xlfn._xlws.FILTER(A1:A3,A1:A3>1)';

// as Excel writes it, with a type before and an array that is not dynamic
const metadata = (dynamic = '1') =>
  '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
  '<metadataTypes count="2"><metadataType name="XLRICHVALUE" cellMeta="1"/><metadataType name="XLDAPR" cellMeta="1"/></metadataTypes>' +
  '<futureMetadata name="XLRICHVALUE" count="1"><bk/></futureMetadata>' +
  `<futureMetadata name="XLDAPR" count="2">${['0', dynamic]
    .map(value => `<bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="${value}" fCollapsed="0"/></ext></extLst></bk>`)
    .join('')}</futureMetadata>` +
  '<cellMetadata count="3"><bk><rc t="1" v="0"/></bk><bk><rc t="2" v="0"/></bk><bk><rc t="2" v="1"/></bk></cellMetadata>' +
  '<valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>';

const cellsOf = xml => Object.fromEntries((xml.match(/<c [^]*?(?:<\/c>|\/>)/g) || []).map(text => [/r="(\w+)"/.exec(text)[1], text]));

const withCells = async (cells, parts = {}) =>
  patch(await fileOf([[1, 0], [2, 0], [3, 0]]), {
    [SHEET]: xml => Object.keys(cells).reduce((text, name) => text.replace(new RegExp(`<c r="${name}">.*?</c>`), cells[name]), xml),
    ...parts,
  });

describe('dynamic array formulas', () => {
  const cell = (name, cm, formula = FILTER) => `<c r="${name}" cm="${cm}"><f t="array" ref="${name}:${name}">${formula}</f><v>2</v></c>`;
  const file = (xml = metadata()) => withCells({B1: cell('B1', 3), B2: cell('B2', 2), B3: cell('B3', 1)}, {[METADATA]: xml});

  it('are still dynamic when the file is written again', async () => {
    const workbook = await load(await file());
    const worksheet = workbook.getWorksheet('S');
    const value = {formula: FILTER, result: 2, ref: 'B1:B1', shareType: 'array', isDynamic: true};
    expect(worksheet.getCell('B1').value).to.deep.equal(value);
    expect(worksheet.getCell('B2').value).to.deep.equal({formula: FILTER, result: 2, ref: 'B2:B2', shareType: 'array'});
    expect(worksheet.getCell('B3').value.isDynamic).to.equal(undefined);
    worksheet.spliceRows(1, 0, []);

    const written = await check(await workbook.xlsx.writeBuffer());
    const cells = cellsOf(written.text(SHEET));
    expect(cells.B2).to.match(/^<c r="B2"[^>]* cm="1"[^>]*><f t="array" ref="B2:B2">/);
    expect(cells.B3 + cells.B4).not.to.include('cm=');
    expect(written.typeOf(METADATA)).to.match(/sheetMetadata\+xml$/);
    expect(written.text('xl/_rels/workbook.xml.rels')).to.match(/relationships\/sheetMetadata" Target="metadata.xml"/);

    const again = await load(await workbook.xlsx.writeBuffer());
    expect(again.getWorksheet('S').getCell('B2').value).to.deep.equal({...value, ref: 'B2:B2'});
    again.getWorksheet('S').getCell('B2').value = 1;
    expect(await partOf(again, METADATA)).to.equal(undefined);
  });

  it('are not, if the file does not say it or its list is broken', async () => {
    for (const xml of [metadata('0'), metadata().slice(0, -20), ' ', '<a/>']) {
      const workbook = await load(await file(xml));
      expect(workbook.getWorksheet('S').getCell('B1').value.isDynamic).to.equal(undefined);
      expect(await partOf(workbook, METADATA)).to.equal(undefined);
    }
  });

  it('can be new', async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    worksheet.addRows([[3], [1], [2]]);
    worksheet.getCell('C1').value = {formula: '_xlfn._xlws.SORT(A1:A3)', result: 1, shareType: 'array', ref: 'C1:C3', isDynamic: true};
    const written = await check(await workbook.xlsx.writeBuffer());
    expect(cellsOf(written.text(SHEET)).C1).to.include(' cm="1"');
    expect(written.parts).to.have.property(METADATA);
  });

  it('are array formulas for the streaming writer, that has no list of them', async () => {
    const {PassThrough} = require('stream');
    const stream = new PassThrough();
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk));
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    const worksheet = workbook.addWorksheet('S');
    worksheet.getCell('A1').value = {formula: 'SORT(B1:B3)', result: 1, shareType: 'array', ref: 'A1:A3', isDynamic: true};
    await workbook.commit();
    const written = await check(Buffer.concat(chunks));
    expect(written.text(SHEET)).to.include('<f t="array" ref="A1:A3">').and.not.to.include('cm=');
  });
});

describe('what-if data tables', () => {
  const formula = '<f t="dataTable" ref="B1:B3" dt2D="1" dtr="1" r1="A1" r2="A2" ca="1"/>';

  it('are there when the file is written again', async () => {
    const workbook = await load(await withCells({B1: `<c r="B1">${formula}<v>5</v></c>`}));
    const worksheet = workbook.getWorksheet('S');
    const {value} = worksheet.getCell('B1');
    expect(value).to.deep.equal({
      shareType: 'dataTable',
      ref: 'B1:B3',
      result: 5,
      dataTable: {dt2D: '1', dtr: '1', r1: 'A1', r2: 'A2', ca: '1'},
    });
    // the same value again
    worksheet.getCell('B1').value = value;
    const attributes = xml => /<f ([^>]*?)\/>/.exec(xml)[1].split(' ').sort();
    expect(attributes(cellsOf(await partOf(workbook, SHEET)).B1)).to.deep.equal(attributes(formula));
  });

  it('move with their cells, and a copy of the row has only the result', async () => {
    const workbook = await load(await withCells({B1: `<c r="B1">${formula}<v>5</v></c>`}));
    const worksheet = workbook.getWorksheet('S');
    worksheet.duplicateRow(1, 1, true);
    expect(worksheet.getCell('B2').value).to.equal(5);
    worksheet.spliceRows(1, 0, []);
    expect(worksheet.getCell('B2').value.ref).to.equal('B2:B5');
  });
});

describe('the usual form of a formula', () => {
  // the engine has a shorter way for the usual form of these cells
  it('reads a formula in the same way with other white space in its tag', async () => {
    const cells = [
      '<f>B1+1</f><v>2</v>',
      '<f>B1&amp;"&lt;"</f><v>-2.5</v>',
      '<f>\n B1\r\n+1</f><v>0</v>',
      '<f>"é😀"</f><v>1e5</v>',
      '<f>1/3</f><v>0.33333333333333331</v>',
      '<f></f><v>2</v>',
      '<f>B1</f><v></v>',
      '<f>B1</f><v> 2 </v>',
      '<f>B1</f><v>2</v><extLst/>',
      '<f>B1</f>',
      '<f>SUM(A:A)</f><v>123456789012345678</v>',
    ];
    const buffer = await fileOf([[1]]);
    const read = async start => {
      const rows = cells.map((cell, i) => `<row r="${i + 1}">${start(`XFD${i + 1}`)}>${cell}</c></row>`).join('');
      const xml = text => text.replace(/<sheetData>.*<\/sheetData>/s, `<sheetData>${rows}</sheetData>`);
      const sheet = (await load(await patch(buffer, {[SHEET]: xml}))).worksheets[0];
      return cells.map((_, i) => sheet.getCell(i + 1, 16384).value);
    };
    const usual = await read(address => `<c r="${address}"`);
    expect(usual[0]).to.deep.equal({formula: 'B1+1', result: 2});
    expect(usual[1]).to.deep.equal({formula: 'B1&"<"', result: -2.5});
    expect(usual[3]).to.deep.equal({formula: '"é😀"', result: 1e5});
    expect(await read(address => `<c  r="${address}"`)).to.deep.equal(usual);
    expect(await read(address => `<c r="${address}" s="0"`)).to.deep.equal(usual);
  });
});
