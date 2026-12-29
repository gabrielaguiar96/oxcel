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

  describe('with something missing, or that Excel does not write', () => {
    it('reads a file without styles, or with some parts of them', async () => {
      const file = await fileOf(ws => {
        ws.getColumn(2).width = 30;
        ws.getColumn(2).font = {bold: true};
        ws.addRow(['a', 1, new Date('2024-02-03T00:00:00Z')]);
        ws.getRow(1).font = {bold: true};
        ws.getCell('C1').border = {top: {style: 'thin'}};
        ws.addTable({name: 'T', ref: 'F1', columns: [{name: 'x', style: {font: {bold: true}}}], rows: [[1]]});
        ws.addConditionalFormatting({
          ref: 'A1:A2',
          rules: [{type: 'expression', formulae: ['TRUE'], style: {font: {bold: true}}}],
        });
      });
      const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
      const xfs = '<cellXfs count="2"><xf/><xf fontId="1" fillId="1" borderId="1" numFmtId="200"/></cellXfs>';
      for (const styles of [null, `<styleSheet ${MAIN}/>`, `<styleSheet ${MAIN}>${xfs}</styleSheet>`]) {
        const changed = await patch(file, {[STYLES]: styles});
        const wb = await load(changed);
        const [ws] = wb.worksheets;
        expect(ws.getColumn(2).width).to.equal(30);
        expect(ws.getCell('A1').value).to.equal('a');
        expect(ws.getCell('B1').value).to.equal(1);
        expect(ws.getCell('C1').font).to.equal(undefined);
        expect((await stream(changed))[0][0].getCell(1).value).to.equal('a');
        const again = await load(await wb.xlsx.writeBuffer());
        expect(again.worksheets[0].getCell('B1').value).to.equal(1);
      }
    });

    const renamed = (from, to) => ({[BOOK]: xml => xml.replace(`name="${from}"`, `name="${to}"`)});

    it('streams a file with something else in the place of the styles', async () => {
      const buffer = await patch(await fileOf(ws => ws.addRow([1])), {[STYLES]: '<other/>'});
      const [[row]] = await stream(buffer);
      expect(row.getCell(1).value).to.equal(1);
    });

    it('keeps the names of sheets that a new sheet may not have', async () => {
      const long = 'Existing Partner Full menu Expansion';
      const file = await fileOf((ws, wb) => {
        ws.getCell('A1').value = {formula: `'${long} 1'!A1`, result: 1};
        wb.addWorksheet('Two');
        wb.addWorksheet('Three');
      });
      const warn = console.warn; // eslint-disable-line no-console
      const warnings = [];
      console.warn = text => warnings.push(text); // eslint-disable-line no-console
      try {
        const changes = {
          [BOOK]: xml =>
            xml
              .replace('name="S"', 'name="History"')
              .replace('name="Two"', `name="${long} 1"`)
              .replace('name="Three"', `name="${long} 2"`),
        };
        const wb = await load(await patch(file, changes));
        const names = ['History', `${long} 1`, `${long} 2`];
        expect(wb.worksheets.map(({name}) => name)).to.deep.equal(names);
        expect(wb.getWorksheet(`${long} 2`).id).to.equal(3);
        const again = await load(await wb.xlsx.writeBuffer());
        expect(again.worksheets.map(({name}) => name)).to.deep.equal(names);
        expect(warnings).to.deep.equal([]);

        // a name that the program gives has the same rules as before
        const [ws, other] = wb.worksheets;
        ws.name = 'History';
        expect(() => {
          other.name = 'History';
        }).to.throw('is protected');
        expect(() => wb.addWorksheet('a/b')).to.throw('cannot include');
        other.name = `${long} 3`;
        expect(other.name).to.equal(long.slice(0, 31));
        other.name = `${long} 4`;
        expect(other.name).to.equal(long.slice(0, 31));
        expect(warnings).to.have.length(2);
      } finally {
        console.warn = warn; // eslint-disable-line no-console
      }
    });

    it('does not read two sheets with the same name', async () => {
      const file = await fileOf((ws, wb) => wb.addWorksheet('Two'));
      let error;
      await load(await patch(file, renamed('Two', 's'))).catch(e => {
        error = e;
      });
      expect(error.message).to.equal('Worksheet name already exists: s');
    });

    it('reads a string with a text before its parts, and with phonetic text', async () => {
      const run = text => `<r><rPr><b/></rPr><t>${text}</t></r>`;
      const phonetic = '<rPh sb="0" eb="1"><t>kana</t></rPh><phoneticPr fontId="1"/>';
      const strings = [`<t/>${run('a')}`, `<t>x</t>${run('a')}${run('b')}`, `<t>y</t>${phonetic}`, `${run('c')}${phonetic}`, `<t>z</t>${run('d')}${phonetic}`];
      const bold = text => ({font: {bold: true}, text});
      const expected = [
        {richText: [bold('a')]},
        {richText: [{text: 'x'}, bold('a'), bold('b')]},
        'y',
        {richText: [bold('c')]},
        {richText: [{text: 'z'}, bold('d')]},
      ];
      const plain = ['a', 'xab', 'y', 'c', 'zd'];

      const shared = await fileWith(
        strings.map((_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>${i}</v></c><c r="B${i + 1}"><v>7</v></c></row>`).join(''),
        {[STRINGS]: xml => xml.replace(/<si>.*<\/si>/, strings.map(text => `<si>${text}</si>`).join(''))}
      );
      const inline = await fileWith(
        strings.map((text, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="inlineStr"><is>${text}</is></c><c r="B${i + 1}"><v>7</v></c></row>`).join('')
      );
      for (const file of [shared, inline]) {
        const ws = (await load(file)).worksheets[0];
        const [rows] = await stream(file);
        expected.forEach((value, i) => {
          expect(ws.getCell(i + 1, 1).value).to.deep.equal(value);
          expect(ws.getCell(i + 1, 2).value).to.equal(7);
          expect(rows[i].getCell(1).text).to.equal(plain[i]);
          expect(rows[i].getCell(2).value).to.equal(7);
        });
      }
    });

    it('reads the drawing of a button or a note with <br>', async () => {
      const file = await fileOf(ws => {
        ws.getCell('A1').value = 1;
        ws.getCell('A1').note = {texts: [{text: 'note', font: {bold: true}}], editAs: 'twoCells'};
      });
      const button =
        '<v:shape id="b"><v:textbox><div>one<br>two<BR clear="all">three<br/>four<br></br></div></v:textbox><x:ClientData ObjectType="Button"/></v:shape>';
      const wb = await load(await patch(file, {'xl/drawings/vmlDrawing1.vml': xml => xml.replace('</xml>', `${button}</xml>`)}));
      const {note} = wb.worksheets[0].getCell('A1');
      expect([note.texts[0].text, note.editAs]).to.deep.equal(['note', 'twoCells']);
    });

    it('gives a sheet another id if the one in the file is too big', async () => {
      const file = await fileOf((ws, wb) => {
        ws.addRow([1]);
        wb.addWorksheet('T').addRow([2]);
      });
      const wb = await load(await patch(file, {[BOOK]: xml => xml.replace('sheetId="1"', 'sheetId="4294967295"')}));
      expect(wb.worksheets.map(({id, name}) => [id, name])).to.deep.equal([[1, 'S'], [2, 'T']]);
      expect((await load(await wb.xlsx.writeBuffer())).getWorksheet('S').getCell('A1').value).to.equal(1);
    });

    it('reads a drawing that is not one of a sheet', async () => {
      const file = await fileOf(ws => ws.addRow([1]));
      const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
      const zipped = await patch(file, {
        'xl/drawings/drawing2.xml':
          '<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><a/></c:userShapes>',
        'xl/drawings/_rels/drawing2.xml.rels': `<Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="x" Target="../media/image1.png"/></Relationships>`,
      });
      expect((await load(zipped)).worksheets[0].getCell('A1').value).to.equal(1);
    });
  });
});
