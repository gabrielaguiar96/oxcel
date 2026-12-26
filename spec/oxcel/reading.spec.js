// Files that other programs write, and that ExcelJS does not open or reads in part
const {expect} = require('chai');
const {SHEET, STRINGS, STYLES, BOOK, load, texts, patch, fileOf, fileWith, stream} = require('./files');

const engines = verquire('engine');

const APP = 'docProps/app.xml';
const CORE = 'docProps/core.xml';
const RELS = 'xl/_rels/workbook.xml.rels';

// <row> becomes <x:row>, as the Open XML SDK of Microsoft and other programs write it
const prefixed = (prefix, uri) => xml =>
  xml
    .replace(/<(\/?)(?=\w+[\s>/])/g, `<$1${prefix}:`)
    .replace(/xmlns="([^"]*)"/, (match, old) => `xmlns:${prefix}="${uri || old}"`);

describe('Files of other programs', () => {
  describe('with a prefix in the names of the elements', () => {
    const makeFile = () =>
      fileOf((ws, wb) => {
        wb.company = 'Company';
        wb.creator = 'Somebody';
        wb.lastModifiedBy = 'Another';
        ws.getColumn(2).width = 30;
        ws.addRow(['text', 1.5, true, {formula: 'B1*2', result: 3}, new Date('2024-02-03T00:00:00Z')]);
        ws.addRow([{richText: [{font: {bold: true}, text: 'rich'}, {text: ' & plain'}]}]);
        ws.getCell('B2').value = {text: 'link', hyperlink: 'https://example.com/'};
        ws.getCell('A1').font = {bold: true, name: 'Arial', size: 9};
        ws.getCell('A3').value = 'x:y <x:row> &lt;x:c>';
        ws.mergeCells('C3:D4');
        wb.addWorksheet('Second').addRow(['other']);
      });
    const check = async file => {
      const wb = await load(file);
      const ws = wb.getWorksheet('S');
      expect(wb.worksheets.map(({name}) => name)).to.deep.equal(['S', 'Second']);
      expect([wb.company, wb.creator, wb.lastModifiedBy]).to.deep.equal(['Company', 'Somebody', 'Another']);
      expect(ws.getColumn(2).width).to.equal(30);
      expect(ws.getCell('A1').value).to.equal('text');
      expect(ws.getCell('A1').font).to.deep.equal({bold: true, name: 'Arial', size: 9});
      expect(ws.getCell('B1').value).to.equal(1.5);
      expect(ws.getCell('C1').value).to.equal(true);
      expect(ws.getCell('D1').value).to.deep.equal({formula: 'B1*2', result: 3});
      expect(ws.getCell('E1').value).to.deep.equal(new Date('2024-02-03T00:00:00Z'));
      expect(ws.getCell('A2').value).to.deep.equal({
        richText: [{font: {bold: true}, text: 'rich'}, {text: ' & plain'}],
      });
      expect(ws.getCell('B2').hyperlink).to.equal('https://example.com/');
      expect(ws.getCell('A3').value).to.equal('x:y <x:row> &lt;x:c>');
      expect(ws.getCell('D4').master.address).to.equal('C3');
      expect(wb.getWorksheet('Second').getCell('A1').value).to.equal('other');

      const [rows] = await stream(file);
      expect(rows.map(({number}) => number)).to.deep.equal([1, 2, 3, 4]);
      expect(rows[0].getCell(1).value).to.equal('text');
      expect(rows[0].getCell(1).font.name).to.equal('Arial');
      expect(rows[0].getCell(2).value).to.equal(1.5);
      expect(rows[0].getCell(4).value).to.deep.equal({formula: 'B1*2', result: 3});
      expect(rows[2].getCell(1).value).to.equal('x:y <x:row> &lt;x:c>');
    };

    const parts = {[SHEET]: 0, 'xl/worksheets/sheet2.xml': 0, [STRINGS]: 0, [STYLES]: 0, [BOOK]: 0, [APP]: 0, [RELS]: 0};
    Object.keys(parts).forEach(name => {
      it(`reads ${name}`, async () => check(await patch(await makeFile(), {[name]: prefixed('x')})));
    });

    it('reads a file with a prefix in all of its parts, whatever it is', async () => {
      const changes = {};
      Object.keys(parts).forEach(name => {
        changes[name] = prefixed('ns0');
      });
      await check(await patch(await makeFile(), changes));
    });

    it('reads the prefix with the names of the strict format', async () => {
      const strict = prefixed('d', 'http://purl.oclc.org/ooxml/spreadsheetml/main');
      await check(await patch(await makeFile(), {[SHEET]: strict, [STRINGS]: strict, [STYLES]: strict, [BOOK]: strict}));
    });

    it('reads the prefix when the root has none', async () => {
      const inside = xml =>
        prefixed('x')(xml)
          .replace(/<x:(sst|worksheet) xmlns:x=("[^"]*")/, '<$1 xmlns=$2 xmlns:x=$2')
          .replace(/<\/x:(sst|worksheet)>/, '</$1>');
      await check(await patch(await makeFile(), {[STRINGS]: inside, [SHEET]: inside}));
    });

    it('reads the properties with the other prefixes that they may have', async () => {
      const file = await makeFile();
      const core = (await texts(file))[CORE];
      const plain = core.replace(/xmlns:cp=/, 'xmlns=').replace(/<(\/?)cp:/g, '<$1');
      const other = core.replace(/xmlns:(cp|dc|dcterms)=/g, 'xmlns:my$1=').replace(/<(\/?)(cp|dc|dcterms):/g, '<$1my$2:');
      expect(plain).to.include('<lastModifiedBy>');
      expect(other).to.include('<mydc:creator>');
      await check(await patch(file, {[CORE]: plain}));
      await check(await patch(file, {[CORE]: other}));
    });

    it('is quick with a prefix that never ends', async () => {
      const file = await makeFile();
      const long = 'x'.repeat(1e5);
      const start = Date.now();
      await load(await patch(file, {[SHEET]: `<${long}`})).catch(() => {});
      await load(await patch(file, {[SHEET]: `<${long}:worksheet xmlns:${long}="a"/>`})).catch(() => {});
      expect(Date.now() - start).to.be.below(2000);
    });
  });

  it('reads a file with unknown properties, or with empty ones', async () => {
    const file = await fileOf((ws, wb) => {
      wb.creator = 'Somebody';
      ws.addRow([1, 'one']);
    });
    const wb = await load(
      await patch(file, {
        [CORE]: xml => xml.replace('<dc:creator>', '<my:thing><dc:creator>No</dc:creator></my:thing><cp:odd/><dc:creator>'),
        [APP]: '<?xml version="1.0"?>\n<Other/>',
        [STRINGS]: xml => xml.replace('</sst>', '<extLst><ext uri="{0}"><a>no</a></ext></extLst></sst>'),
      })
    );
    expect(wb.creator).to.equal('Somebody');
    expect(wb.company).to.equal(undefined);
    expect(wb.getWorksheet('S').getRow(1).values.slice(1)).to.deep.equal([1, 'one']);
  });

  describe('without the numbers of rows and cells', () => {
    // the values of each row that has some
    const valuesOf = async file => {
      const sheet = (await load(file)).worksheets[0];
      const values = {};
      sheet.eachRow((row, number) => {
        values[number] = {};
        row.eachCell((cell, col) => {
          values[number][col] = cell.value;
        });
      });
      const [rows] = await stream(file);
      const streamed = {};
      rows.forEach(row => {
        if (row.hasValues) streamed[row.number] = {};
        row.eachCell((cell, col) => {
          streamed[row.number][col] = cell.value;
        });
      });
      expect(streamed).to.deep.equal(values);
      return values;
    };

    it('puts them after the ones before', async () => {
      const rows = [
        '<row><c><v>1</v></c><c t="str"><v>b</v></c></row>',
        '<row/>',
        '<row><c/><c t="inlineStr"><is><t>c</t></is></c><c r="F3"><v>2</v></c><c><f>F3*2</f><v>4</v></c></row>',
        '<row r="10" ht="30"><c><v>5</v></c><c><v> 6 </v></c><c><v>7</v></c></row>',
        '<row s="1"><c r="C11"><v>8</v></c><c t="b"><v>1</v></c></row>',
      ];
      expect(await valuesOf(await fileWith(rows.join('')))).to.deep.equal({
        1: {1: 1, 2: 'b'},
        3: {2: 'c', 6: 2, 7: {formula: 'F3*2', result: 4}},
        10: {1: 5, 2: 6, 3: 7},
        11: {3: 8, 4: true},
      });
    });

    it('finds the link and the note of such a cell', async () => {
      const file = await fileWith('<row><c><v>1</v></c><c t="str"><v>text</v></c></row>', {}, ws => {
        ws.getCell('B1').value = {text: 'text', hyperlink: 'https://example.com/'};
        ws.getCell('A1').value = 1;
        ws.getCell('A1').note = 'a note';
      });
      const ws = (await load(file)).worksheets[0];
      expect(ws.getCell('B1').value).to.deep.equal({text: 'text', hyperlink: 'https://example.com/'});
      expect(ws.getCell('A1').note).to.equal('a note');
    });

    it('counts the rows of a long sheet, with and without XML that the engines do not know', async () => {
      for (const odd of ['', '<!-- -->']) {
        const rows = Array.from({length: 30000}, (_, i) =>
          i % 1000 === 500 ? `<row r="${2 * i}"><c><v>${2 * i}</v></c></row>` : `<row><c><v>0</v></c><c><v>${i}</v></c></row>`
        );
        const {strict} = engines;
        engines.strict = strict && !odd;
        try {
          const file = await fileWith(odd + rows.join(''));
          const expected = [];
          rows.forEach((row, i) => expected.push(i % 1000 === 500 ? 2 * i : (expected[i - 1] || 0) + 1));
          const [streamed] = await stream(file);
          expect(streamed.map(({number}) => number)).to.deep.equal(expected);
          const ws = (await load(file)).worksheets[0];
          expect(ws.getCell('B500').value).to.equal(499);
          expect(ws.getCell('A1000').value).to.equal(1000);
          expect(ws.lastRow.number).to.equal(Math.max(...expected));
        } finally {
          engines.strict = strict;
        }
      }
    });
  });
});
