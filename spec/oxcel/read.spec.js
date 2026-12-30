// Reading must give the same workbook as the original ExcelJS.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const Original = require('exceljs-original');
const {operations, apply, edit, snapshot} = require('./random-sheet');
const {parts, expectSameParts, corpus} = require('./oracle');
const {known, knownError} = require('./known-changes');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');

const DATA = path.join(__dirname, '../integration/data');

const load = async (lib, buffer, options) => {
  const wb = new lib.Workbook();
  await wb.xlsx.load(buffer, options);
  return wb;
};

const attempt = async promise => {
  try {
    return {value: await promise};
  } catch (error) {
    return {error: error.message};
  }
};

// what a user sees
const look = ws => [
  // ExcelJS forgets the rows that have only `hidden` or `outlineLevel`
  {...ws.model, rows: ws.model.rows.filter(row => row.cells.length || row.height)},
  ws.getSheetValues(),
  [ws.rowCount, ws.actualRowCount, ws.columnCount, ws.actualColumnCount, (ws.columns || []).length],
  ws.dimensions.model,
];

const plain = value => JSON.parse(JSON.stringify(value, known));

// a small file with this sheet data, strings and styles
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const file = async ({data, strings, after = '', change}) => {
  const wb = new Original.Workbook();
  wb.created = wb.modified = new Date(1.6e12);
  const ws = wb.addWorksheet('a');
  ws.getCell('A1').value = 'x';
  ws.getCell('A1').font = {bold: true};
  ws.getCell('B1').value = new Date();
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  zip.file('xl/worksheets/sheet1.xml', `${HEAD}<worksheet ${MAIN}><sheetData>${data}</sheetData>${after}</worksheet>`);
  if (strings !== undefined) zip.file('xl/sharedStrings.xml', `${HEAD}<sst ${MAIN}>${strings}</sst>`);
  if (change) change(zip);
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

const same = async (buffer, options) => {
  const [actual, expected] = [
    await attempt(load(ExcelJS, buffer, options)),
    await attempt(load(Original, buffer, options)),
  ];
  expect(knownError(actual.error, expected.error)).to.equal(expected.error);
  if (expected.error) return;
  // one sheet at a time: some have many cells
  expect(actual.value.worksheets.length).to.equal(expected.value.worksheets.length);
  expected.value.worksheets.forEach((ws, i) => {
    const [a, b] = [actual.value.worksheets[i], ws].map(sheet => JSON.stringify(look(sheet), known));
    // the order of the keys may differ
    if (a !== b) expect(JSON.parse(a)).to.deep.equal(JSON.parse(b));
  });
  const rest = ({value}) => {
    Object.defineProperty(value, 'worksheets', {value: []});
    const model = plain(value.model);
    // ExcelJS drops the names that are not a list of ranges
    model.definedNames = model.definedNames.filter(({formula}) => !formula);
    return model;
  };
  expect(rest(actual)).to.deep.equal(rest(expected));
};

const ODD_CELLS = {
  'empty values': '<row r="1"><c r="A1"><v></v></c><c r="B1" s="1"><v></v></c><c r="C1" t="str"><v></v></c><c r="D1" s="1"/><c r="E1"/></row>',
  'numbers': '<row r="1"><c r="A1"><v>1e5</v></c><c r="B1"><v> 7 </v></c><c r="C1"><v>1.5abc</v></c><c r="D1"><v>-0</v></c><c r="E1"><v>.5</v></c><c r="F1"><v>123456789012345678901</v></c><c r="G1"><v>0x10</v></c><c r="H1"><v>-</v></c><c r="I1" t="n"><v>007</v></c></row>',
  'dates': '<row r="1"><c r="A1" s="2"><v>43831.5</v></c><c r="B1" s="2" t="d"><v>2020-01-01</v></c><c r="C1" s="2"><f>A1</f><v>43831</v></c><c r="D1" s="2"><v>-1</v></c></row>',
  'booleans': '<row r="1"><c r="A1" t="b"><v>1</v></c><c r="B1" t="b"><v>0</v></c><c r="C1" t="b"><v>true</v></c><c r="D1" t="b"><f>A1</f><v>0</v></c></row>',
  'entities': '<row r="1"><c r="A1" t="str"><v>a &amp; b &lt;&#65;&#x42;&gt;</v></c><c r="B1" t="inlineStr"><is><t>a &amp;amp; b</t></is></c><c r="C1" t="str"><f>"&amp;amp;"&amp;"x"</f><v>&lt;</v></c></row>',
  'line ends': '<row r="1"><c r="A1" t="str"><v>a\r\nb\rc&#13;d</v></c><c r="B1" t="inlineStr"><is><t xml:space="preserve"> a\r\n</t></is></c></row>',
  'inline rich text': '<row r="1"><c r="A1" t="inlineStr"><is><r><t>a</t></r><r><rPr><b/></rPr><t>b</t></r></is></c><c r="C1" t="inlineStr"><is><t/></is></c></row>',
  'inline phonetic text': '<row r="1"><c r="B1" t="inlineStr"><is><t>a</t><rPh sb="0" eb="1"><t>x</t></rPh></is></c><c r="C1"><v>1</v></c></row><row r="2"><c r="A2"><v>1</v></c></row>',
  'formulas': '<row r="1"><c r="A1"><f>1+1</f><v>2</v></c><c r="B1" t="str"><f>"a"</f><v>a</v></c><c r="C1" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="D1"><f>A1</f></c><c r="E1"><f ca="1">NOW()</f><v>0</v></c><c r="F1"><f/><v>3</v></c></row>',
  'shared formulas': '<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">B1*2</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>4</v></c></row><row r="3"><c r="A3"><f t="shared" si="0"></f><v>6</v></c><c r="B3"><f t="array" ref="B3:B4">A1:A2</f><v>1</v></c></row>',
  'errors': '<row r="1"><c r="A1" t="e"><v>#N/A</v></c></row>',
  'a value before the formula': '<row r="1"><c r="A1"><v>2</v><f>1+1</f></c></row>',
  'a cell twice': '<row r="1"><c r="A1"><v>1</v></c><c r="A1"><v>2</v></c><c r="C1"><v>3</v></c><c r="B1"><v>4</v></c></row>',
  'rows out of order': '<row r="3"><c r="A3"><v>3</v></c></row><row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="B3"><v>4</v></c></row>',
  'row attributes': '<row r="1" spans="1:2" s="1" customFormat="1" ht="20.5" customHeight="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1" outlineLevel="2"/><row r="3" hidden="true" ht="0"></row><row r="4" collapsed="0"><c r="B4"><v>1</v></c></row>',
  'single quotes and spaces': "<row  r='1' ><c  r = 'A1'  s='1' ><v>1</v></c >\n<c\n r=\"B1\"><v>2</v></c></row >",
  'single quotes and odd spaces': "<row  r='1' ><c  r = 'A1'  s='1' ><v>1</v></c>\n<c\n r=\"B1\"><v>2</v></c></row>",
  'single quotes': "<row  r='1' ><c  r='A1'  s='1' ><v>1</v></c>\n<c\n r=\"B1\"><v>2</v></c></row>",
  'attributes with > inside': '<row r="1" x="a"><c r="A1"><f ref="A1">A2&gt;1</f><v>1</v></c></row>',
  'comments': '<row r="1"><!-- <c r="B1"><v>9</v></c> --><c r="A1"><v>1</v></c></row>',
  'a comment in a cell': '<row r="1"><c r="A1"><!-- <v>3</v> --><v>1</v></c><c r="B1"><v>1<!-- 2 -->5</v></c></row>',
  'a cell without a reference': '<row r="1"><c r="A1"><v>1</v></c><c><v>2</v></c></row>',
  'an address of another row': '<row r="1"><c r="A2"><v>1</v></c></row>',
  'a big gap': '<row r="1"><c r="A1"><v>1</v></c></row><row r="300"><c r="AZ300"><v>1</v></c></row>',
  'an unknown entity': '<row r="1"><c r="A1" t="str"><v>&nope;</v></c></row>',
  'bad xml': '<row r="1"><c r="A1"><v>1</c></row>',
  'no such style': '<row r="1"><c r="A1" s="99"><v>1</v></c></row>',
  'nothing': '',
};

// what the engines give back to the original code
const REFUSED = ['inline phonetic text', 'single quotes and odd spaces', 'single quotes and spaces', 'comments', 'an address of another row', 'an unknown entity'];

const STRINGS = {
  'plain': '<si><t>a</t></si><si><t xml:space="preserve"> b </t></si><si><t/></si><si/><si><t></t></si>',
  'rich': '<si><r><t>a</t></r><r><rPr><b/><sz val="9"/></rPr><t xml:space="preserve"> b</t></r></si><si><t>x</t></si>',
  'phonetic': '<si><t>a</t><rPh sb="0" eb="1"><t>b</t></rPh><phoneticPr fontId="1"/></si>',
  'escapes': '<si><t>_x0041__x000D_ _x00zz_ _x41_</t></si><si><t>_xD83D__xDE00_</t></si><si><t>a&amp;amp;b&#10;c\r\nd</t></si>',
  'pretty': '<si>\n  <t>a</t>\n</si>\n',
  'unicode': '<si><t>ação 😀 \u2028</t></si><si><t>depois</t></si>',
};

describe('reading', function() {
  this.timeout(60000);

  corpus().forEach(({name, buffer}) => {
    it(`gives the same workbook for ${name}`, () => same(buffer));
  });

  Object.keys(ODD_CELLS).forEach(name => {
    it(`gives the same cells: ${name}`, async () => {
      const {strict} = engines;
      engines.strict = strict && !REFUSED.includes(name);
      try {
        await same(await file({data: ODD_CELLS[name], strings: '<si><t>x</t></si>'}));
      } finally {
        engines.strict = strict;
      }
    });
  });

  Object.keys(STRINGS).forEach(name => {
    it(`gives the same shared strings: ${name}`, async () => {
      const n = STRINGS[name].split('<si').length - 1;
      const cells = Array.from({length: n}, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>${i}</v></c></row>`);
      await same(await file({data: cells.join(''), strings: STRINGS[name]}));
    });
  });

  it('gives the same cells for links and comments', async () => {
    const wb = new Original.Workbook();
    const ws = wb.addWorksheet('a');
    ws.addRow([1, 'a', null, {text: 'link', hyperlink: 'http://a'}]);
    ws.getCell('A1').note = 'one';
    // ExcelJS loses the note of a cell without a style too. See notes.spec.js
    ws.getCell('C1').font = {bold: true};
    ws.getCell('C1').note = 'on nothing';
    ws.getCell('B1').value = {text: 'other', hyperlink: 'http://b', tooltip: 't'};
    ws.getCell('B1').note = 'two';
    for (let i = 0; i < 50; i++) ws.addRow([i, {formula: `A${i + 1}`, result: i}]);
    await same(await wb.xlsx.writeBuffer());
  });

  // the tags of all the rows come as one text, from many threads
  it('gives the same height, level and style to each of many rows', async () => {
    const tags = ['ht="20.5" customHeight="1"', 'outlineLevel="2"', 'x="ação 😀" ht="7" hidden="1"', '', 's="1" customFormat="1"', 'x="é" ht="9"'];
    const rows = Array.from({length: 9000}, (_, i) => `<row r="${i + 1}" ${tags[(i * 7 + (i >> 8)) % 6]}><c r="A${i + 1}"><v>${i}</v></c></row>`);
    await same(await file({data: rows.join('')}));
  });

  // the strings that are more than a text come as one too
  it('gives each of many cells its own string', async () => {
    const strings = ['<t>ação 😀</t>', '<t>a_b é</t>', '<r><t>é </t></r><r><rPr><b/></rPr><t>😀</t></r>', '<t xml:space="preserve"> x </t>', '<r><rPr><i/></rPr><t>ß&amp;</t></r>'];
    const list = Array.from({length: 9000}, (_, i) => `<si>${strings[(i * 3 + (i >> 9)) % 5].replace(/<\/t>/, `${i}</t>`)}</si>`);
    const rows = list.map((_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>${i}</v></c></row>`);
    const bytes = await file({data: rows.join(''), strings: list.join('')});
    await same(bytes);
    const wb = await load(ExcelJS, bytes);
    await same(await wb.xlsx.writeBuffer());
  });

  it('gives the same limits', async () => {
    const files = ['fibonacci.xlsx', 'many-columns.xlsx'].map(name => fs.readFileSync(path.join(DATA, name)));
    for (const buffer of files) {
      for (const n of [1, 2, 10, 15, 18, 19, 20, 21, 40]) {
        await same(buffer, {maxRows: n});
        await same(buffer, {maxCols: n});
        await same(buffer, {maxRows: 3, maxCols: n});
      }
    }
    await same(files[0], {ignoreNodes: ['sheetData', 'dataValidations']});
  });

  it('fails like the original for something that is not a workbook', async () => {
    const good = fs.readFileSync(path.join(DATA, 'fibonacci.xlsx'));
    await same(Buffer.from('not a zip'));
    await same(Buffer.alloc(0));
    await same(good.subarray(0, good.length >> 1));
    await same(good.subarray(0, good.length - 10));
    await same(good.subarray(100));
    await same(undefined);
    await same({});
  });

  it('reads the same from every type of input', async () => {
    const good = fs.readFileSync(path.join(DATA, 'fibonacci.xlsx'));
    await same(new Uint8Array(good));
    await same(new Uint8Array(good).buffer);
    await same(good.toString('base64'), {base64: true});
    await same(good.toString('latin1'));
  });

  it('gives back unusual files to the original code', async () => {
    const good = await file({data: '<row r="1"><c r="A1"><v>1</v></c></row>'});
    const {strict} = engines;
    engines.strict = false;
    try {
      await same(Buffer.concat([Buffer.from('some bytes before the zip'), good]));
      await same(await file({data: ODD_CELLS.numbers, change: zip => zip.file('xl/worksheets/../other.xml', 'x')}));
    } finally {
      engines.strict = strict;
    }
  });

  it('keeps the same rows after random edits of a file', async () => {
    // without merges and notes, see random-sheet.js
    const source = apply(Original, operations(8, 60)).workbook;
    source.worksheets.forEach(ws => {
      Object.keys(ws._merges).forEach(address => ws.unMergeCells(address));
      ws.eachRow(row => row.eachCell(cell => {
        cell._comment = undefined;
      }));
      ws.getCell('A1').font = {size: 20};
      ws.getColumn(2).numFmt = 'dd/mm/yyyy';
    });
    const buffer = await source.xlsx.writeBuffer();
    for (let seed = 2000; seed < 2060; seed++) {
      const list = operations(seed, 12);
      const [expected, actual] = await Promise.all([Original, ExcelJS].map(lib => load(lib, buffer)));
      const {name} = expected.worksheets[0];
      const errors = [expected, actual].map((wb, i) => edit(wb, wb.getWorksheet(name), i ? operations(seed, 12) : list));
      expect(errors[1], `seed ${seed}`).to.deep.equal(errors[0]);
      // a rich text that moves has another type in the model of ExcelJS, but not in the file.
      // And a width of 9 is not custom there
      const [a, b] = [actual, expected].map(wb =>
        JSON.parse(JSON.stringify(wb.worksheets.map(snapshot)).replace(/"type":8/g, '"type":3').replace(/"isCustomWidth":true/g, '"isCustomWidth":false'))
      );
      expect(a, `seed ${seed}`).to.deep.equal(b);
      const written = await Promise.all([expected, actual].map(wb => attempt(wb.xlsx.writeBuffer())));
      expect(written[1].error).to.equal(written[0].error);
      if (!written[0].error) expectSameParts(await parts(written[1].value), await parts(written[0].value));
    }
  });

  it('reads the last cell that a sheet can have', async () => {
    const data = '<row r="1"><c r="A1"><v>1</v></c></row><row r="1048576"><c r="XFD1048576"><v>2</v></c></row>';
    const ws = (await load(ExcelJS, await file({data}))).worksheets[0];
    expect(ws.rowCount).to.equal(1048576);
    expect(ws.getCell('XFD1048576').value).to.equal(2);
    expect(ws.actualRowCount).to.equal(2);
  });

  it('does not make the rows that nobody asks for', async () => {
    const wb = await load(ExcelJS, fs.readFileSync(path.join(DATA, 'fibonacci.xlsx')));
    const ws = wb.worksheets[0];
    if (!engines.engine) return;
    expect(ws.rowCount).to.equal(19);
    ws.getRow(5);
    expect(Object.keys(ws._madeRows)).to.deep.equal(['4']);
    expect(ws.actualRowCount).to.equal(19);
  });
});
