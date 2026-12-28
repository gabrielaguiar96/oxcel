// Files that Excel opens, and that came out of oxcel so that Excel had to repair them. Each one is as a program wrote it
const {Readable} = require('stream');
const {load, write, loadAll, byType} = require('./kept');
const {patch, xmlOf, SHEET} = require('./patch');

const ExcelJS = verquire('exceljs');

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const APP = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const STYLES = 'xl/styles.xml';

const simple = async (changes, fill = sheet => sheet.addRow([1])) => {
  const wb = new ExcelJS.Workbook();
  fill(wb.addWorksheet('a'));
  return patch(await wb.xlsx.writeBuffer(), changes);
};

describe('what Excel had to repair', () => {
  it('the version of a program with a prefix that the new file does not have', async () => {
    const app = `<ap:Properties xmlns:ap="${APP}"><ap:Application>Other</ap:Application><ap:AppVersion>15.0300</ap:AppVersion></ap:Properties>`;
    const text = await xmlOf(await load(await simple({'docProps/app.xml': () => app})), 'docProps/app.xml');
    expect(text).to.include('<AppVersion>15.0300</AppVersion>').and.not.include('ap:');
  });

  it('the numbers of a program that does not say its name, which are a beta of Excel with the name of Excel', async () => {
    const versionOf = async attributes => {
      const buffer = await simple({'xl/workbook.xml': xml => xml.replace(/<fileVersion[^>]*>/, `<fileVersion ${attributes}/>`)});
      return /<fileVersion[^>]*>/.exec(await xmlOf(await load(buffer), 'xl/workbook.xml'))[0];
    };
    const own = '<fileVersion appName="xl" lastEdited="5" lowestEdited="5" rupBuild="9303"/>';
    expect(await versionOf('lastEdited="4" lowestEdited="4" rupBuild="3820"')).to.equal(own);
    expect(await versionOf('appName="xl" lastEdited="7" rupBuild="1"')).to.include('lastEdited="7"').and.include('rupBuild="1"');
  });

  it('a sheet whose rel has another prefix, and it was not in the workbook', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const other = xml => xml.replace(/ r:id="/g, ` xmlns:d3p1="${REL}" d3p1:id="`);
    const buffer = await simple({'xl/workbook.xml': other, [SHEET]: other}, sheet => {
      sheet.addTable({name: 'T', ref: 'A1', columns: [{name: 'x'}], rows: [[1]]});
      sheet.getCell('D1').value = {text: 'x', hyperlink: 'https://example.com/'};
    });
    const wb = await load(buffer);
    expect(wb.warnings).to.deep.equal([]);
    expect(wb.worksheets.map(({name}) => name)).to.deep.equal(['a']);
    expect(wb.worksheets[0].getTable('T').name).to.equal('T');
    expect(wb.worksheets[0].getCell('D1').hyperlink).to.equal('https://example.com/');
  });

  it('a date out of the years that Excel knows, as the day when the file was made', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('a');
    for (const [year, isIn] of [[1600, false], [1601, true], [9999, true], [10000, false], [46985, false]]) {
      wb.created = new Date(Date.UTC(year, 0, 1));
      expect((await xmlOf(wb, 'docProps/core.xml')).includes('<dcterms:created')).to.equal(isIn);
    }
  });

  // not a repair: Excel took the spaces away
  describe('spaces around the text of a cell', () => {
    const XSI = ' xml:space="preserve"';
    const fill = sheet => {
      sheet.addRow([{formula: 'A9', result: ' a'}, {formula: 'A9', result: 'a\n'}, {formula: 'A9', result: 'a b'}, {formula: 'A9', result: ''}]);
      sheet.addRow([{formula: ' A9', result: 1}, {formula: 'A9 ', result: ' '}, {formula: 'A9', result: ' x', date1904: false}]);
      // the second one is shared
      sheet.fillFormula('A3:B3', ' A9 ', [' p', 'q']);
    };
    const expected = [
      `<f>A9</f><v${XSI}> a</v>`, `<f>A9</f><v${XSI}>a\n</v>`, '<f>A9</f><v>a b</v>', '<f>A9</f><v></v>',
      `<f${XSI}> A9</f><v>1</v>`, `<f${XSI}>A9 </f><v${XSI}> </v>`, `<f>A9</f><v${XSI}> x</v>`,
    ];

    it('stay in the results and formulas', async () => {
      const wb = new ExcelJS.Workbook();
      fill(wb.addWorksheet('a'));
      const xml = await xmlOf(wb, SHEET);
      expected.forEach(cell => expect(xml).to.include(cell));
      expect(xml).to.match(/<f [^>]*xml:space="preserve"[^>]*> A9 <\/f><v xml:space="preserve"> p<\/v>/);
      const same = await load(await wb.xlsx.writeBuffer());
      const [sheet] = same.worksheets;
      expect(sheet.getCell('A1').result).to.equal(' a');
      expect(sheet.getCell('B1').result).to.equal('a\n');
      expect(sheet.getCell('A2').formula).to.equal(' A9');
      expect(sheet.getCell('A3').result).to.equal(' p');
      expect(await xmlOf(same, SHEET)).to.include(expected[0]).and.include(expected[5]);
    });

    it('stay in the texts of a stream without a list of texts', async () => {
      const chunks = [];
      const {Writable} = require('stream');
      const stream = new Writable({write: (chunk, _, done) => { chunks.push(chunk); done(); }});
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useSharedStrings: false});
      const ws = wb.addWorksheet('a');
      ws.addRow([' a', 'a b', 'b ', {text: ' link', hyperlink: 'https://example.com/'}]).commit();
      await wb.commit();
      const file = Buffer.concat(chunks);
      const zip = await require('jszip').loadAsync(file);
      const xml = await zip.file(SHEET).async('string');
      expect([...xml.matchAll(/<v[^/]*<\/v>/g)].map(([v]) => v)).to.deep.equal([`<v${XSI}> a</v>`, '<v>a b</v>', `<v${XSI}>b </v>`, `<v${XSI}> link</v>`]);
    });
  });

  it('a font whose name has no letters', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('a').getCell('A1').value = 1;
    wb.worksheets[0].getCell('A1').font = {name: '', size: 17};
    expect(await xmlOf(wb, STYLES)).to.match(/<font><sz val="17"\/><\/font>/);
  });

  describe('names with a function of Excel 4 macros', () => {
    const names = {
      color: 'GET.CELL(63,a!$A$1)',
      sum: 'EVALUATE("1+1")',
      list: 'INDEX(FILES("*"),1)',
      text: 'LEN("FILES(1)")',
      sheet: 'SUM(\'NAMES(1)\'!$A$1,1)',
      own: '[0]!FILES(1)',
      other: 'MYFILES(1)',
    };
    const xml = Object.entries(names).map(([name, text]) => `<definedName name="${name}">${text}</definedName>`);
    const buffer = () => simple({'xl/workbook.xml': text => text.replace('</sheets>', `</sheets><definedNames>${xml.join('')}</definedNames>`)});
    const inFile = text => [...text.matchAll(/<definedName name="(\w+)"/g)].map(([, name]) => name);

    it('are not in an .xlsx, which Excel would not open', async () => {
      const wb = await load(await buffer());
      expect(wb.warnings).to.deep.equal([]);
      expect(inFile(await xmlOf(wb, 'xl/workbook.xml'))).to.deep.equal(['text', 'sheet', 'own', 'other']);
      expect(wb.warnings.map(({feature, count}) => [feature, count])).to.deep.equal([['macros', 3]]);
    });

    it('are in an .xlsm', async () => {
      const wb = await load(await buffer());
      const file = await write(wb, {macros: true});
      expect(inFile(file.text('xl/workbook.xml'))).to.deep.equal(Object.keys(names));
      expect(wb.warnings).to.deep.equal([]);
    });
  });

  describe('pivot tables', () => {
    const RELS = 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels';
    const files = file => byType(file, /pivotTable\+xml|pivotCacheDefinition\+xml/);

    it('with a rel that says nothing, as Google Sheets writes it', async () => {
      const usual = files(await write(await loadAll()));
      const wb = await loadAll(parts => {
        parts[RELS] = parts[RELS].replace('</Relationships>', '<Relationship Type="x" TargetMode="External"/></Relationships>');
      });
      expect(files(await write(wb))).to.deep.equal(usual);
      expect(usual).to.have.length.above(1);
    });

    it('without their data, which stayed as a table of nothing', async () => {
      const wb = await loadAll(parts => {
        delete parts['xl/pivotCache/pivotCacheDefinition1.xml'];
        delete parts[RELS];
      });
      expect(wb.warnings).to.have.length.above(0);
      const file = await write(wb);
      expect(byType(file, /pivotTable\+xml/).filter(name => !file.text(name.replace(/[^/]*$/, '_rels/$&.rels')).includes('pivotCacheDefinition'))).to.deep.equal([]);
      expect(file.names.filter(name => /pivotCacheDefinition1\.xml$/.test(name))).to.deep.equal([]);
    });
  });

  describe('formats in two forms', () => {
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const HANCOM = 'http://schemas.haansoft.com/office/spreadsheet/8.0';
    const EXCEL = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const both = (space, choice, fallback) =>
      `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:p="${space}" Requires="p">${choice}</mc:Choice>` +
      `${fallback === undefined ? '' : `<mc:Fallback>${fallback}</mc:Fallback>`}</mc:AlternateContent>`;
    const font = (name, more = '') => `<font><sz val="11"/><name val="${name}"/>${more}</font>`;
    const dxf = color => `<dxf><font><color rgb="${color}"/></font></dxf>`;
    const sheet = `<styleSheet xmlns="${MAIN}">
      <fonts count="4">${font('A')}${both(HANCOM, font('no', '<p:size val="1"/>'), font('B'))}${both(EXCEL, font('C'), font('no'))}${font('D')}</fonts>
      <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${both(HANCOM, '<fill/>', '<fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill>')}</fills>
      <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
      <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
      <cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${both(HANCOM, '<xf/>', '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>')}<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>
      <dxfs count="2">${both(HANCOM, dxf('FF111111'), dxf('FF222222'))}${dxf('FF333333')}</dxfs>
      <tableStyles count="1"><tableStyle name="x" pivot="0" count="1"><tableStyleElement type="headerRow" dxfId="1"/></tableStyle></tableStyles></styleSheet>`;
    const cells = '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"><v>1</v></c><c r="C1" s="2"><v>1</v></c><c r="D1" s="3"><v>1</v></c></row></sheetData>';
    const file = () => simple({[STYLES]: () => sheet, [SHEET]: xml => xml.replace(/<sheetData>.*<\/sheetData>/, cells)});

    it('have the one that Excel takes', async () => {
      const wb = await load(await file());
      const row = wb.worksheets[0].getRow(1);
      expect([2, 3, 4].map(n => row.getCell(n).font.name)).to.deep.equal(['B', 'C', 'D']);
      expect(row.getCell(2).fill.fgColor).to.deep.equal({argb: 'FF00FF00'});
      const text = await xmlOf(wb, STYLES);
      const [, list] = /<dxfs count="2">(.*)<\/dxfs>/.exec(text);
      expect(list.match(/rgb="\w+"/g)).to.deep.equal(['rgb="FF222222"', 'rgb="FF333333"']);
      expect(text).to.include('dxfId="1"').and.not.include('AlternateContent');
    });

    it('and so have those of a stream', async () => {
      const names = [];
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([await file()]), {worksheets: 'emit', styles: 'cache'});
      for await (const worksheet of reader) for await (const row of worksheet) row.eachCell(({style}) => names.push((style.font || {}).name));
      expect(names).to.deep.equal([undefined, 'B', 'C', 'D']);
    });
  });
});
