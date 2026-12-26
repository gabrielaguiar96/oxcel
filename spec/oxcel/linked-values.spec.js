// Values that became another one when a file was read or written: a number, a date, true or an error in a
// cell with a link, and the result of a formula in the shared strings.
const {PassThrough, Readable} = require('stream');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const LINK = 'http://a.b/';

const load = async buffer => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  return wb;
};
const partOf = async (buffer, name) => (await JSZip.loadAsync(buffer)).file(name).async('string');
const sheetOf = buffer => partOf(buffer, 'xl/worksheets/sheet1.xml');
// {A1: '<c r="A1" ...>...</c>'}
const cellsOf = xml => Object.fromEntries((xml.match(/<c [^>]*?(?:\/>|>.*?<\/c>)/g) || []).map(cell => [/r="(\w+)"/.exec(cell)[1], cell]));

// A file with these cells. Style 1 is a date
const fileOf = async ({cells, links = [], date1904 = false}) => {
  const wb = new ExcelJS.Workbook();
  wb.properties.date1904 = date1904;
  wb.addWorksheet('S').getCell('A1').value = new Date(Date.UTC(2023, 2, 15));
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const hyperlinks = links.map(ref => `<hyperlink ref="${ref}" r:id="rId9"/>`).join('');
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData><row r="1">${cells.join('')}</row></sheetData>${hyperlinks && `<hyperlinks>${hyperlinks}</hyperlinks>`}</worksheet>`
  );
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${REL}/hyperlink" Target="${LINK}" TargetMode="External"/></Relationships>`
  );
  zip.file(
    'xl/sharedStrings.xml',
    `<sst xmlns="${MAIN}"><si><t>none</t></si><si><t>shared</t></si><si><r><t>two </t></r><r><rPr><b/></rPr><t>fonts</t></r></si></sst>`
  );
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

// The file that a function makes with the streaming writer
const stream = async (options, fill) => {
  const output = new PassThrough();
  const chunks = [];
  output.on('data', chunk => chunks.push(chunk));
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream: output, ...options});
  const ws = wb.addWorksheet('S');
  fill(ws);
  ws.commit();
  await wb.commit();
  return Buffer.concat(chunks);
};

describe('a value that is not a text', () => {
  describe('with a link', () => {
    // 15 March 2023, 06:00
    const DAY = new Date(Date.UTC(2023, 2, 15, 6));
    const serialOf = date1904 => (date1904 ? 45000.25 - 1462 : 45000.25);

    [false, true].forEach(date1904 => {
      it(`stays what it is in a file${date1904 ? ' with dates from 1904' : ''}`, async () => {
        const cells = [
          '<c r="A1"><v>5</v></c>',
          '<c r="B1"><v>0</v></c>',
          '<c r="C1" t="b"><v>1</v></c>',
          '<c r="D1" t="b"><v>0</v></c>',
          `<c r="E1" s="1"><v>${serialOf(date1904)}</v></c>`,
          '<c r="F1" t="e"><v>#N/A</v></c>',
        ];
        const texts = [5, 0, true, false, DAY, {error: '#N/A'}];
        const buffer = await fileOf({cells, links: ['A1', 'B1', 'C1', 'D1', 'E1', 'F1'], date1904});
        const wb = await load(buffer);
        const check = book =>
          texts.forEach((text, i) =>
            expect(book.worksheets[0].getCell(1, i + 1).value).to.deep.equal({text, hyperlink: LINK})
          );
        check(wb);
        const result = await wb.xlsx.writeBuffer();
        const xml = await sheetOf(result);
        const written = cellsOf(xml);
        cells.forEach((cell, i) => expect(written[`${'ABCDEF'[i]}1`]).to.equal(cell));
        expect(xml.match(/<hyperlink /g)).to.have.length(6);
        const again = await load(result);
        check(again);
        expect(again.worksheets[0].getCell('E1').numFmt).to.equal(wb.worksheets[0].getCell('E1').numFmt);
      });
    });

    const VALUES = {
      A1: [5, /^<c r="A1"><v>5<\/v><\/c>$/],
      B1: [0, /^<c r="B1"><v>0<\/v><\/c>$/],
      C1: [true, /^<c r="C1" t="b"><v>1<\/v><\/c>$/],
      D1: [false, /^<c r="D1" t="b"><v>0<\/v><\/c>$/],
      E1: [DAY, /^<c r="E1" s="\d+"><v>[\d.]+<\/v><\/c>$/],
      F1: [{error: '#N/A'}, /^<c r="F1" t="e"><v>#N\/A<\/v><\/c>$/],
    };
    const fill = ws => {
      const row = ws.getRow(1);
      Object.keys(VALUES).forEach(address => {
        row.getCell(address.slice(0, 1)).value = {text: VALUES[address][0], hyperlink: LINK};
      });
      row.getCell('G').value = {text: '5', hyperlink: LINK};
      row.getCell('H').value = {text: 'a page', hyperlink: LINK, tooltip: 'go'};
      row.commit();
    };
    const expectValues = async (buffer, date1904) => {
      const xml = await sheetOf(buffer);
      const cells = cellsOf(xml);
      Object.keys(VALUES).forEach(address => expect(cells[address]).to.match(VALUES[address][1]));
      ['G1', 'H1'].forEach(address => expect(cells[address]).to.match(/ t="(s|str)"/));
      expect(xml.match(/<hyperlink /g)).to.have.length(8);
      const wb = await load(buffer);
      expect(!!wb.properties.date1904).to.equal(date1904);
      const [ws] = wb.worksheets;
      Object.keys(VALUES).forEach(address =>
        expect(ws.getCell(address).value).to.deep.equal({text: VALUES[address][0], hyperlink: LINK})
      );
      expect(ws.getCell('G1').value).to.deep.equal({text: '5', hyperlink: LINK});
      expect(ws.getCell('H1').value).to.deep.equal({text: 'a page', hyperlink: LINK, tooltip: 'go'});
    };

    [false, true].forEach(date1904 => {
      const more = date1904 ? ', with dates from 1904' : '';
      it(`stays what it is in a new workbook${more}`, async () => {
        const wb = new ExcelJS.Workbook();
        wb.properties.date1904 = date1904;
        fill(wb.addWorksheet('S'));
        await expectValues(await wb.xlsx.writeBuffer(), date1904);
      });
    });

    // it has no dates from 1904
    [true, false].forEach(useSharedStrings => {
      it(`stays what it is in WorkbookWriter, useSharedStrings: ${useSharedStrings}`, async () => {
        await expectValues(await stream({useSharedStrings}, fill), false);
      });
    });

    it('is a link for the cell', () => {
      const ws = new ExcelJS.Workbook().addWorksheet('S');
      [0, false, 5].forEach(text => {
        const cell = ws.getCell('A1');
        cell.value = {text, hyperlink: LINK};
        expect(cell.type).to.equal(ExcelJS.ValueType.Hyperlink);
        expect(cell.value).to.deep.equal({text, hyperlink: LINK});
      });
    });

    it('is #NUM! if Excel has no such number', async () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('S');
      ws.addRow([NaN, Infinity, new Date(NaN)].map(text => ({text, hyperlink: LINK})));
      const cells = cellsOf(await sheetOf(await wb.xlsx.writeBuffer()));
      ['A1', 'B1', 'C1'].forEach(address => expect(cells[address]).to.include(' t="e"><v>#NUM!</v>'));
    });
  });

  describe('of a formula, in the shared strings', () => {
    const CELLS = [
      '<c r="A1" t="s"><f>D1</f><v>1</v></c>',
      '<c r="B1" t="s"><f>D1&amp;""</f><v>2</v></c>',
      '<c r="C1" t="s" s="1"><f>D1</f><v>1</v></c>',
      '<c r="D1" t="s"><v>1</v></c>',
    ];

    it('is the text, and the file has it', async () => {
      const wb = await load(await fileOf({cells: CELLS}));
      const [ws] = wb.worksheets;
      expect(ws.getCell('A1').value).to.deep.equal({formula: 'D1', result: 'shared'});
      expect(ws.getCell('B1').value).to.deep.equal({formula: 'D1&""', result: 'two fonts'});
      expect(ws.getCell('C1').value).to.deep.equal({formula: 'D1', result: 'shared'});
      expect(ws.getCell('D1').value).to.equal('shared');
      const cells = cellsOf(await sheetOf(await wb.xlsx.writeBuffer()));
      expect(cells.A1).to.equal('<c r="A1" t="str"><f>D1</f><v>shared</v></c>');
      expect(cells.B1).to.match(/^<c r="B1" t="str"><f>.*<\/f><v>two fonts<\/v><\/c>$/);
      expect(cells.C1).to.equal('<c r="C1" s="1" t="str"><f>D1</f><v>shared</v></c>');
    });

    it('is the text in a cell with a link', async () => {
      const wb = await load(await fileOf({cells: CELLS, links: ['A1']}));
      const cells = cellsOf(await sheetOf(await wb.xlsx.writeBuffer()));
      expect(cells.A1).to.equal('<c r="A1" t="str"><f>D1</f><v>shared</v></c>');
    });

    ['99', '-1', 'x'].forEach(number => {
      it(`is not there, with a warning, if there is no string ${number}`, async () => {
        const wb = await load(await fileOf({cells: [`<c r="A1" t="s"><f>D1</f><v>${number}</v></c>`, CELLS[3]]}));
        expect(wb.worksheets[0].getCell('A1').value).to.deep.equal({formula: 'D1'});
        expect(wb.worksheets[0].getCell('D1').value).to.equal('shared');
        expect(wb.warnings.map(({message}) => message)).to.deep.equal([
          'xl/sharedStrings.xml has no text for some cells, so the workbook may not have all of it',
        ]);
      });
    });

    const readAll = async options => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([await fileOf({cells: CELLS})]), options);
      const values = [];
      for await (const ws of reader) for await (const row of ws) values.push(...row.values.slice(1));
      return values;
    };

    [undefined, 'cache'].forEach(styles => {
      it(`is the text in WorkbookReader${styles ? ', also with styles' : ''}`, async () => {
        expect(await readAll({sharedStrings: 'cache', ...(styles && {styles})})).to.deep.equal([
          {formula: 'D1', result: 'shared'},
          {formula: 'D1&""', result: 'two fonts'},
          {formula: 'D1', result: 'shared'},
          'shared',
        ]);
      });
    });

    it('says which string it is in WorkbookReader without them, as for any cell', async () => {
      const [first, second, third, plain] = await readAll({sharedStrings: 'ignore'});
      expect(plain).to.deep.equal({sharedString: 1});
      expect(first).to.deep.equal({formula: 'D1', result: {sharedString: 1}});
      expect(second.result).to.deep.equal({sharedString: 2});
      expect(third.result).to.deep.equal({sharedString: 1});
    });
  });
});
