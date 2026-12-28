// XML that is right and that Excel does not write, but reads. ExcelJS loses it, or takes it for something else
const {Readable} = require('stream');
const JSZip = require('jszip');
const {load, write, sheetText} = require('./kept');
const {patch, SHEET} = require('./patch');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');

const STRINGS = 'xl/sharedStrings.xml';
const STYLES = 'xl/styles.xml';
const BOOK = 'xl/workbook.xml';

const simple = async (changes, values = [1]) => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('a').addRow(values);
  return patch(await wb.xlsx.writeBuffer(), changes);
};
const withRow = cells => ({[SHEET]: xml => xml.replace(/<row .*<\/row>/, `<row r="1">${cells}</row>`)});

const streamed = async buffer => {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {styles: 'cache', worksheets: 'emit'});
  const values = [];
  for await (const sheet of reader) for await (const row of sheet) values.push(row.values.slice(1));
  return values[0];
};
const loaded = async buffer => (await load(buffer)).worksheets[0].getRow(1).values.slice(1);
const WAYS = {'at once': loaded, 'in a stream': streamed};

describe('files of other programs', () => {
  // an engine leaves some of these to the original code
  const {strict} = engines;
  before(() => {
    engines.strict = false;
  });
  after(() => {
    engines.strict = strict;
  });

  Object.entries(WAYS).forEach(([how, read]) => {
    it(`a text in a CDATA, ${how}`, async () => {
      const cells = [
        '<c r="A1" t="inlineStr"><is><t><![CDATA[a < b & c]]></t></is></c>',
        '<c r="B1" t="inlineStr"><is><t>x<![CDATA[y]]>z</t></is></c>',
        '<c r="C1" t="str"><v><![CDATA[w]]></v></c>',
        '<c r="D1"><f><![CDATA[1<2]]></f><v>1</v></c>',
        '<c r="E1"><v><![CDATA[12]]></v></c>',
        '<c r="F1" t="inlineStr"><is><t><![CDATA[</c></row></sheetData>]]></t></is></c>',
      ].join('');
      expect(await read(await simple(withRow(cells)))).to.deep.equal([
        'a < b & c', 'xyz', 'w', {formula: '1<2', result: 1}, 12, '</c></row></sheetData>',
      ]);
    });

    it(`a shared string in a CDATA, ${how}`, async () => {
      const changes = {[STRINGS]: xml => xml.replace('<t>first</t>', '<t><![CDATA[<b>]]></t>')};
      expect(await read(await simple(changes, ['first', 'second']))).to.deep.equal(['<b>', 'second']);
    });

    it(`true and false as words, ${how}`, async () => {
      const cell = (address, value, formula = '') => `<c r="${address}" t="b">${formula}<v>${value}</v></c>`;
      const f = '<f>A9</f>';
      const cells = [
        cell('A1', 'false'), cell('B1', 'true'), cell('C1', 0), cell('D1', 1), cell('E1', 'false', f), cell('F1', 'true', f),
      ].join('');
      expect(await read(await simple(withRow(cells)))).to.deep.equal([
        false, true, false, true, {formula: 'A9', result: false}, {formula: 'A9', result: true},
      ]);
    });
  });

  it('number formats that count from 0', async () => {
    const file = code => simple({
      [STYLES]: xml => xml
        .replace(/<fonts/, `<numFmts count="1"><numFmt numFmtId="0" formatCode="${code}"/></numFmts><fonts`)
        .replace(/<cellXfs.*<\/cellXfs>/, '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left"/></xf></cellXfs>'),
      ...withRow('<c r="A1" s="1"><v>41550</v></c>'),
    });
    const wb = await load(await file('dd\\.mm\\.yyyy'));
    expect(wb.worksheets[0].getCell('A1').numFmt).to.equal('dd.mm.yyyy');
    expect(wb.worksheets[0].getCell('A1').value).to.deep.equal(new Date(Date.UTC(2013, 9, 3)));
    // what many programs write
    expect((await load(await file('General'))).worksheets[0].getCell('A1').numFmt).to.equal(undefined);
  });

  if (process.env.OXCEL_ENGINE !== 'legacy') {
    describe('that are not UTF-8', () => {
      const utf16 = text => Buffer.from(`\ufeff${text}`, 'utf16le');
      const ENCODINGS = {
        // the theme has names in Japanese
        'ISO-8859-1': text => Buffer.from(text.replace(/[^\0-\xff]/gu, char => `&#${char.codePointAt(0)};`), 'latin1'),
        'UTF-16': utf16,
        'a UTF-16 that begins with the other byte': text => utf16(text).swap16(),
      };
      const encode = async (names, name, folder = '/') => {
        const wb = new ExcelJS.Workbook();
        wb.addWorksheet('Série').addRow(['Situação', 'São Paulo', 1]);
        wb.worksheets[0].getCell('A1').font = {name: 'Fonte ç', size: 9};
        const from = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
        const to = new JSZip();
        for (const file of Object.values(from.files).filter(({dir}) => !dir)) {
          const text = await file.async('string');
          const label = name.startsWith('ISO') ? name : 'UTF-16';
          const isOther = !names || names.includes(file.name);
          const data = isOther ? ENCODINGS[name](text.replace('encoding="UTF-8"', `encoding="${label}"`)) : text;
          to.file(file.name.replace(/\//g, folder), data, {createFolders: false});
        }
        return to.generateAsync({type: 'nodebuffer'});
      };
      const look = async wb => {
        const [sheet] = wb.worksheets;
        expect(wb.warnings).to.deep.equal([]);
        expect(sheet.name).to.equal('Série');
        expect(sheet.getRow(1).values.slice(1)).to.deep.equal(['Situação', 'São Paulo', 1]);
        expect(sheet.getCell('A1').font.name).to.equal('Fonte ç');
      };

      Object.keys(ENCODINGS).forEach(name => {
        it(`${name}, in all parts and in some`, async () => {
          for (const names of [undefined, [SHEET], [STRINGS], [STYLES], [BOOK], [STRINGS, BOOK]]) {
            const wb = await load(await encode(names, name));
            await look(wb);
            const file = await write(wb);
            expect(sheetText(file, 'Série')).to.include('encoding="UTF-8"');
            await look(await load(await wb.xlsx.writeBuffer()));
          }
        });
      });

      it('with the names of parts that Windows has', async () => look(await load(await encode(undefined, 'ISO-8859-1', '\\'))));

      it('an encoding that nobody knows is read as before', async () => {
        const wb = await load(await simple({[SHEET]: xml => xml.replace('encoding="UTF-8"', 'encoding="x-nobody"')}));
        expect(wb.worksheets[0].getCell('A1').value).to.equal(1);
      });
    });
  }
});
