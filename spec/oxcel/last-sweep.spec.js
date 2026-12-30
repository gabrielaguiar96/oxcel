// What still changed when a file of Excel, LibreOffice, Google Sheets, WPS, Hancom Office, openpyxl,
// XlsxWriter or Apache POI was opened and saved: one test for each kind.
const assert = require('assert');
const {execFileSync} = require('child_process');
const path = require('path');
const {PassThrough, Readable} = require('stream');
const {inspect} = require('util');
const JSZip = require('jszip');
const x = require('./package');
const {pack, MAIN, REL, SHEET, ROOT} = require('./everything');
const {load, write, sheetText} = require('./kept');

const ExcelJS = verquire('exceljs');
const {HEAD, PNG, rels, types} = x;
const COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

const OFFICE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const STYLES = `${HEAD}<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
const DATE = '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>';
// `xfs` go after the first one
const stylesWith = (xfs, change = text => text) =>
  change(STYLES.replace(/<cellXfs count="1">(.*?)<\/cellXfs>/, (match, first) => `<cellXfs>${first}${xfs}</cellXfs>`));

// The parts of a small file. `body` is all that a sheet has, or its cells
const small = (body, {styles = STYLES, strings, workbook = '', sheetRels, parts = {}, bookRels = {}} = {}) => ({
  '_rels/.rels': rels({rId1: [`${REL}/officeDocument`, 'xl/workbook.xml']}),
  'xl/workbook.xml': [`${HEAD}<workbook ${ROOT}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>${workbook}</workbook>`, types.xlsx],
  'xl/_rels/workbook.xml.rels': rels({
    rId1: ['sheet', 'worksheets/sheet1.xml'],
    rId2: [`${REL}/styles`, 'styles.xml'],
    ...(strings ? {rId3: [`${REL}/sharedStrings`, 'sharedStrings.xml']} : {}),
    ...bookRels,
  }),
  'xl/styles.xml': [styles, `${OFFICE}styles+xml`],
  ...(strings ? {'xl/sharedStrings.xml': [`${HEAD}<sst xmlns="${MAIN}">${strings}</sst>`, `${OFFICE}sharedStrings+xml`]} : {}),
  'xl/worksheets/sheet1.xml': [
    `${HEAD}<worksheet ${ROOT}>${body.startsWith('<c ') ? `<sheetData><row r="1">${body}</row></sheetData>` : body}</worksheet>`,
    SHEET,
  ],
  ...(sheetRels ? {'xl/worksheets/_rels/sheet1.xml.rels': rels(sheetRels)} : {}),
  ...parts,
});
const file = (...args) => pack(small(...args));
// a picture at one cell, with a size
const ONE_CELL = picture =>
  `<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="190500" cy="190500"/>${picture}<xdr:clientData/></xdr:oneCellAnchor>`;
const again = async buffer => sheetText(await write(await load(buffer)), 'S');
const cellOf = (xml, address) => (new RegExp(`<c r="${address}"[^>]*?(?:/>|>.*?</c>)`).exec(xml) || [])[0];
const valueOf = async (buffer, address = 'A1') => (await load(buffer)).getWorksheet('S').getCell(address).value;

const streamed = async (buffer, options) => {
  const values = {};
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {worksheets: 'emit', sharedStrings: 'cache', styles: 'cache', hyperlinks: 'cache', ...options});
  for await (const sheet of reader) {
    for await (const row of sheet) row.eachCell(cell => (values[cell.address] = cell.value));
  }
  return values;
};
const written = async (fill, options) => {
  const chunks = [];
  const stream = new PassThrough();
  stream.on('data', chunk => chunks.push(chunk));
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useStyles: true, useSharedStrings: true, ...options});
  await fill(wb);
  await wb.commit();
  return Buffer.concat(chunks);
};

describe('the last things that a file lost', () => {
  describe('files of other programs', () => {
    const PLAIN = '<c r="A1"><v>1</v></c><c r="B1" t="str"><v>two</v></c>';

    it('reads what is kept of a file where all names have a prefix', async () => {
      const parts = small(`<sheetPr><tabColor rgb="FF123456"/></sheetPr><sheetData><row r="1">${PLAIN}</row></sheetData><customSheetViews><customSheetView guid="{66666666-FFFF-4FFF-8FFF-000000000001}" scale="70"/></customSheetViews>`);
      const [text] = parts['xl/worksheets/sheet1.xml'];
      parts['xl/worksheets/sheet1.xml'][0] = text
        .replace(/<(\/?)(?=\w)/g, '<$1x:')
        .replace('xmlns=', 'xmlns:x=');
      const buffer = await pack(parts);
      expect(await valueOf(buffer, 'B1')).to.equal('two');
      const xml = await again(buffer);
      expect(xml).to.include('scale="70"').and.to.include('FF123456');
    });

    it('finds a rel when the prefix is not r', async () => {
      const parts = small(
        `<sheetData><row r="1">${PLAIN}</row></sheetData><hyperlinks><hyperlink ref="B1" r:id="rId1"/></hyperlinks>`,
        {sheetRels: {rId1: ['hyperlink', 'http://a.b/', 'External']}}
      );
      ['xl/workbook.xml', 'xl/worksheets/sheet1.xml'].forEach(name => {
        parts[name][0] = parts[name][0].replace(/\br:id/g, 'rel:id').replace(/xmlns:r=/, 'xmlns:rel=');
      });
      const buffer = await pack(parts);
      expect(await valueOf(buffer, 'B1')).to.deep.equal({text: 'two', hyperlink: 'http://a.b/'});
      expect(await streamed(buffer)).to.have.property('A1', 1);
    });

    it(String.raw`reads a zip with xl\workbook.xml`, async () => {
      const zip = await JSZip.loadAsync(await file(PLAIN));
      const other = new JSZip();
      for (const name of Object.keys(zip.files)) {
        if (!zip.files[name].dir) other.file(name.replace(/\//g, '\\'), await zip.file(name).async('nodebuffer'), {createFolders: false});
      }
      const buffer = await other.generateAsync({type: 'nodebuffer'});
      expect(await valueOf(buffer, 'B1')).to.equal('two');
      expect(await streamed(buffer)).to.deep.equal({A1: 1, B1: 'two'});
      expect(await again(buffer)).to.include('<v>1</v>');
    });

    it('reads the fonts of Hancom Office, which are there twice', async () => {
      const twice = inner =>
        `<mc:AlternateContent xmlns:mc="${COMPATIBILITY}"><mc:Choice xmlns:hs="http://schemas.haansoft.com/office/spreadsheet/8.0" Requires="hs">${inner}</mc:Choice><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;
      const font = (size, name) => `<font><sz val="${size}"/><name val="${name}"/></font>`;
      const xf = id => `<xf numFmtId="0" fontId="${id}" fillId="0" borderId="0" xfId="0" applyFont="1"/>`;
      const styles = stylesWith(twice(xf(1)) + xf(2), text =>
        text
          .replace('</fonts>', `${twice(font(9, 'Arial'))}${font(20, 'Verdana')}</fonts>`)
          .replace('</cellStyles>', `</cellStyles><dxfs count="2">${twice('<dxf><font><b/></font></dxf>')}<dxf><font><i/></font></dxf></dxfs><tableStyles count="1"><tableStyle name="Mine" count="1"><tableStyleElement type="wholeTable" dxfId="1"/></tableStyle></tableStyles>`)
      );
      const buffer = await file('<c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>2</v></c>', {styles});
      const wb = await load(buffer);
      expect(wb.getWorksheet('S').getCell('A1').font).to.include({size: 9, name: 'Arial'});
      expect(wb.getWorksheet('S').getCell('B1').font).to.include({size: 20, name: 'Verdana'});
      const text = (await write(wb)).text('xl/styles.xml');
      expect(text).to.match(/<dxfs count="2"><dxf><font><b\/><\/font><\/dxf><dxf><font><i\/><\/font><\/dxf><\/dxfs>/);
    });

    it('reads the sides of a border of a strict file', async () => {
      const styles = stylesWith('<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>', text =>
        text.replace('</borders>', '<border><start style="thin"/><end style="double"/><top/><bottom/><diagonal/></border></borders>')
      );
      const cell = (await load(await file('<c r="A1" s="1"><v>1</v></c>', {styles}))).getWorksheet('S').getCell('A1');
      expect(cell.border).to.deep.include({left: {style: 'thin'}, right: {style: 'double'}});
    });
  });

  describe('texts', () => {
    it('reads a text in a CDATA', async () => {
      const cells = '<c r="B1" t="inlineStr"><is><t><![CDATA[c & d]]></t></is></c><c r="C1" t="str"><v><![CDATA[<e>]]></v></c>';
      const expected = {B1: 'c & d', C1: '<e>'};
      const plain = await file(cells);
      expect(await streamed(plain)).to.deep.equal(expected);
      const sheet = (await load(plain)).getWorksheet('S');
      Object.keys(expected).forEach(address => expect(sheet.getCell(address).value).to.equal(expected[address]));

      // the engines leave such shared strings to the code of ExcelJS
      const shared = await file('<c r="A1" t="s"><v>0</v></c>', {strings: '<si><t><![CDATA[a < b]]></t></si>'});
      expect(await streamed(shared)).to.deep.equal({A1: 'a < b'});
      if (!['rust', 'js'].includes(process.env.OXCEL_ENGINE)) expect(await valueOf(shared)).to.equal('a < b');
    });

    it('reads the characters with a code in the text of a cell', async () => {
      const buffer = await file('<c r="A1" t="inlineStr"><is><t>a_x0009_b_x005F_x0041_</t></is></c>');
      expect(await valueOf(buffer)).to.equal('a\tb_x0041_');
      expect(await streamed(buffer)).to.deep.equal({A1: 'a\tb_x0041_'});
    });

    it('reads < of a result only once', async () => {
      const buffer = await file('<c r="A1" t="str"><f>B1</f><v>a&amp;lt;b</v></c><c r="B1" t="str"><v>&amp;amp;</v></c>');
      const sheet = (await load(buffer)).getWorksheet('S');
      expect(sheet.getCell('A1').result).to.equal('a&lt;b');
      expect(sheet.getCell('B1').value).to.equal('&amp;');
      const values = await streamed(buffer);
      expect(values.A1.result).to.equal('a&lt;b');
      expect(values.B1).to.equal('&amp;');
    });

    it('keeps the characters of a file that XML has no place for', async () => {
      const strings = '<si><t>a_x000D_\nb_x0001_</t></si><si><r><t>c_x000b_</t></r><r><rPr><b/></rPr><t>d</t></r></si><si><t>_x005F_x0001_</t></si>';
      const buffer = await file('<c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c>', {strings});
      const expectAll = async found => {
        const sheet = (await load(found)).getWorksheet('S');
        expect(sheet.getCell('A1').value).to.equal('a\r\nb\x01');
        expect(sheet.getCell('B1').value.richText.map(({text}) => text)).to.deep.equal(['c\x0b', 'd']);
        expect(sheet.getCell('C1').value).to.equal('_x0001_');
      };
      await expectAll(buffer);
      await expectAll(await (await load(buffer)).xlsx.writeBuffer());
    });

    it('writes such characters for who asks for them', async () => {
      const text = 'a\0\r\nb\x01\x1f\x7f\uffff_x0041_';
      const less = 'a\nb_x0041_';
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('S');
      ws.addRow([text, {richText: [{text}, {font: {bold: true}, text: 'c'}]}]);
      ws.getCell('A1').note = text;
      const expectAll = async (options, expected) => {
        const sheet = (await load(await wb.xlsx.writeBuffer(options))).getWorksheet('S');
        expect(sheet.getCell('A1').value).to.equal(expected);
        expect(sheet.getCell('B1').value.richText[0].text).to.equal(expected);
        const {note} = sheet.getCell('A1');
        expect(typeof note === 'string' ? note : note.texts[0].text).to.equal(expected);
      };
      // as in ExcelJS
      await expectAll(undefined, less);
      await expectAll({controlCharacters: true}, text);
      expect((await write(wb, {controlCharacters: true})).text('xl/sharedStrings.xml')).to.include('a_x0000__x000D_\nb_x0001__x001F__x007F__xFFFF__x005F_x0041_');

      const fill = book => book.addWorksheet('S').addRow([text]).commit();
      expect(await streamed(await written(fill))).to.deep.equal({A1: less});
      expect(await streamed(await written(fill, {controlCharacters: true}))).to.deep.equal({A1: text});
    });

    it('gives a stream the fonts of a text of the cell itself, for who asks for them', async () => {
      const buffer = await file('<c r="A1" t="inlineStr"><is><r><t xml:space="preserve">a </t></r><r><rPr><b/><sz val="9"/></rPr><t>b</t></r></is></c><c r="B1" t="inlineStr"><is><t>plain</t></is></c>');
      expect(await streamed(buffer)).to.deep.equal({A1: 'a b', B1: 'plain'});
      const second = {font: {bold: true, size: 9}, text: 'b'};
      expect(await streamed(buffer, {inlineRichText: true})).to.deep.equal({A1: {richText: [{font: null, text: 'a '}, second]}, B1: 'plain'});
      expect(await valueOf(buffer)).to.deep.equal({richText: [{text: 'a '}, second]});
    });
  });

  describe('values', () => {
    it('keeps the kind of a value with a link', async () => {
      const cells = ['<c r="A1"><v>5</v></c>', '<c r="B1" t="b"><v>0</v></c>', '<c r="C1" s="1"><v>45000.25</v></c>', '<c r="D1" t="e"><v>#N/A</v></c>'];
      const links = ['A', 'B', 'C', 'D'].map(column => `<hyperlink ref="${column}1" r:id="rId1"/>`).join('');
      const buffer = await file(`<sheetData><row r="1">${cells.join('')}</row></sheetData><hyperlinks>${links}</hyperlinks>`, {
        styles: stylesWith(DATE),
        sheetRels: {rId1: ['hyperlink', 'http://a.b/', 'External']},
      });
      const xml = await again(buffer);
      cells.forEach(cell => expect(xml).to.include(cell));
      expect(xml.match(/<hyperlink /g)).to.have.length(4);
    });

    it('reads the texts of a file with an indent in a stream', async () => {
      const buffer = await file('<c r="A1" t="str">\n  <v>a </v>\n  </c><c r="B1">\n  <f>A2</f>\n  <v>1</v>\n  </c>');
      const wb = await load(buffer);
      const expected = {A1: 'a ', B1: {formula: 'A2', result: 1}};
      expect(await streamed(buffer)).to.deep.equal(expected);
      expect(Object.fromEntries(['A1', 'B1'].map(address => [address, wb.getWorksheet('S').getCell(address).value]))).to.deep.equal(expected);
    });

    it('reads the result of a formula from the shared strings, and from the cell', async () => {
      const buffer = await file('<c r="A1" t="s"><f>B1</f><v>0</v></c><c r="B1" t="inlineStr"><f>C1</f><is><t>in</t></is></c>', {
        strings: '<si><t>shared</t></si>',
      });
      const sheet = (await load(buffer)).getWorksheet('S');
      expect(sheet.getCell('A1').value).to.deep.equal({formula: 'B1', result: 'shared'});
      expect(sheet.getCell('B1').value).to.deep.equal({formula: 'C1', result: 'in'});
    });

    it('says when a cell has the formula of another one, and that one is not there', async () => {
      const {warnings} = await load(
        await pack({
          ...small(
            '<c r="A1"><f t="shared" si="0"/><v>1</v></c><c r="B1" t="str"><f t="shared" si="0"/><v>x</v></c>' +
              // this one has a text of its own, and the next ones are as Excel writes them
              '<c r="C1"><f t="shared" si="1">1+1</f><v>2</v></c>' +
              '<c r="D1"><f t="shared" ref="D1:E1" si="2">D2+1</f><v>1</v></c><c r="E1"><f t="shared" si="2"/><v>1</v></c>'
          ),
          'xl/workbook.xml': [
            `${HEAD}<workbook ${ROOT}><sheets><sheet name="S" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId9"/></sheets></workbook>`,
            types.xlsx,
          ],
          'xl/_rels/workbook.xml.rels': rels({
            rId1: ['sheet', 'worksheets/sheet1.xml'],
            rId2: [`${REL}/styles`, 'styles.xml'],
            rId9: ['sheet', 'worksheets/sheet2.xml'],
          }),
          // the one of the other sheet does not count
          'xl/worksheets/sheet2.xml': [
            `${HEAD}<worksheet ${ROOT}><sheetData><row r="1"><c r="A1"><f t="shared" si="2"/><v>1</v></c></row></sheetData></worksheet>`,
            SHEET,
          ],
        })
      );
      expect(warnings.map(({feature, worksheet, count}) => [feature, worksheet, count])).to.deep.equal([
        ['formulas', 'S', 2],
        ['formulas', 'Other', 1],
      ]);
      expect(warnings[0].message).to.include('They have only their last result');
    });

    it('writes a time as Excel does', async () => {
      // 07:00, and dates with parts of a millisecond
      const numbers = ['0.2916666666666667', '45306.123456789', '0.64604166', '45000.99999'];
      const cells = numbers.map((number, i) => `<c r="${'ABCD'[i]}1" s="1"><v>${number}</v></c>`);
      const formula = '<c r="E1" s="1"><f>A1</f><v>0.2916666666666667</v></c>';
      const buffer = await file(cells.join('') + formula, {styles: stylesWith(DATE)});
      const wb = await load(buffer);
      const xml = sheetText(await write(wb), 'S');
      cells.concat(formula).forEach(cell => expect(xml).to.include(cell));

      // a new time, and one that changes
      const sheet = wb.getWorksheet('S');
      expect(sheet.getCell('A1').value.toISOString()).to.equal('1899-12-30T07:00:00.000Z');
      sheet.getCell('A1').value = new Date(Date.UTC(1899, 11, 30, 7));
      sheet.getCell('B1').value.setUTCHours(12, 0, 0, 0);
      const changed = sheetText(await write(wb), 'S');
      expect(cellOf(changed, 'A1')).to.equal(cells[0]);
      expect(cellOf(changed, 'B1')).to.include('<v>45306.5</v>');
    });

    it('keeps parts of a millisecond, and not another last digit of the same time', async () => {
      // the first two are 12:34:56.789 as other programs write it, the others are between two milliseconds
      const cells = ['45306.5242683912', '45306.524268391213', '45306.52426839', '45306.5242683999'].map(
        (number, i) => `<c r="${'ABCD'[i]}1" s="1"><v>${number}</v></c>`
      );
      const buffer = await file(cells.join(''), {styles: stylesWith(DATE)});
      const wb = await load(buffer);
      const {value} = wb.getWorksheet('S').getCell('D1');
      expect(value).to.deep.equal(new Date(Date.UTC(2024, 0, 15, 12, 34, 56, 790)));
      expect(Object.keys(value)).to.deep.equal([]);
      const xml = sheetText(await write(wb), 'S');
      const exact = `${Date.UTC(1899, 11, 30, 0) / -864e5 + Date.UTC(2024, 0, 15, 12, 34, 56, 789) / 864e5}`;
      const numberOf = address => +/<v>([^<]*)/.exec(cellOf(xml, address))[1];
      expect(Math.abs(numberOf('A1') - exact)).to.be.below(1e-11);
      expect(numberOf('B1')).to.equal(numberOf('A1'));
      expect(numberOf('C1')).to.equal(45306.52426839);
      expect(numberOf('D1')).to.equal(45306.5242683999);
    });

    it('keeps parts of a millisecond in a cell that is read, moved, copied or styled, and hides them', async () => {
      const numbers = [45306.123456789, 45306.5242683999, 45307.5242683999];
      const cells = numbers.map((number, i) => `<c r="${'ABC'[i]}1" s="1"><v>${number}</v></c>`).join('');
      const buffer = await file(cells, {styles: stylesWith(DATE)});
      const numbersOf = async wb => {
        const xml = sheetText(await write(wb), 'S');
        return (xml.match(/<v>[^<]*/g) || []).map(text => +text.slice(3));
      };
      const sheetOf = async () => (await load(buffer)).getWorksheet('S');

      let sheet = await sheetOf();
      sheet.getRow(1).font = {bold: true};
      expect(await numbersOf(sheet.workbook)).to.deep.equal(numbers);

      sheet = await sheetOf();
      const {values} = sheet.getRow(1);
      sheet.getRow(1).eachCell((cell, i) => {
        expect(cell.value).to.equal(values[i]);
        expect(cell.type).to.equal(ExcelJS.ValueType.Date);
        assert.deepStrictEqual(cell.value, new Date(cell.value.getTime()));
        expect(inspect(cell.value)).to.equal(inspect(new Date(cell.value.getTime())));
      });
      expect(await numbersOf(sheet.workbook)).to.deep.equal(numbers);

      sheet = await sheetOf();
      sheet.spliceColumns(1, 1);
      sheet.getCell('D1').value = sheet.getCell('A1').value;
      sheet.getCell('E1').value = new Date(sheet.getCell('A1').value.getTime());
      const [first, second, copy, whole] = await numbersOf(sheet.workbook);
      expect([first, second, copy]).to.deep.equal([numbers[1], numbers[2], numbers[1]]);
      expect(whole).to.equal((25569 * 864e5 + sheet.getCell('A1').value.getTime()) / 864e5);
      expect(whole).to.not.equal(copy);

      // a workbook with another first day has the same date, with its parts
      sheet = await sheetOf();
      const date = sheet.getRow(1).values[1];
      const other = await sheetOf();
      sheet.workbook.properties.date1904 = true;
      other.workbook.properties.date1904 = true;
      const moved = numbers[0] - 1462;
      expect(Math.round((moved - 24107) * 864e5)).to.equal(date.getTime());
      expect((await numbersOf(sheet.workbook))[0]).to.equal(moved);
      expect((await numbersOf(other.workbook))[0]).to.equal(moved);

      // and nothing of it stays with a date that somebody changes
      sheet = await sheetOf();
      sheet.getCell('A1').value.setSeconds(7, 0);
      expect((await numbersOf(sheet.workbook))[0]).to.equal((25569 * 864e5 + sheet.getCell('A1').value.getTime()) / 864e5);
    });

    it('keeps parts of a millisecond from a stream to another one if somebody asks for them', async () => {
      const buffer = await file('<c r="A1" s="1"><v>45306.123456789</v></c><c r="B1" s="1"><v>45306.5</v></c>', {styles: stylesWith(DATE)});
      const ms = Math.round((45306.123456789 - 25569) * 864e5);
      const copied = async options => {
        const values = await streamed(buffer, options);
        expect(values.A1).to.deep.equal(new Date(ms));
        const copy = await written(wb => {
          const sheet = wb.addWorksheet('S');
          sheet.addRow([values.A1, values.B1]).commit();
          sheet.commit();
        });
        const xml = await (await JSZip.loadAsync(copy)).file('xl/worksheets/sheet1.xml').async('string');
        return xml.match(/<v>[^<]*/g).map(text => Number(text.slice(3)));
      };
      expect(await copied({exactDates: true})).to.deep.equal([45306.123456789, 45306.5]);
      // it takes time, so a stream does not do it for nobody
      const whole = [(25569 * 864e5 + ms) / 864e5, 45306.5];
      expect(await copied()).to.deep.equal(whole);
      expect(await copied({exactDates: false})).to.deep.equal(whole);
    });

    it('writes a time as Excel does if the dates start in 1904', async () => {
      const buffer = await file('<c r="A1" s="1"><v>0.2916666666666667</v></c>', {styles: stylesWith(DATE)});
      const zip = await JSZip.loadAsync(buffer);
      zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml').async('string')).replace('<sheets>', '<workbookPr date1904="1"/><sheets>'));
      expect(await again(await zip.generateAsync({type: 'nodebuffer'}))).to.include('<v>0.2916666666666667</v>');
    });

    it('keeps the errors of new functions, also with a new picture in a cell', async () => {
      const rich = (tag, namespace, inner) => `${HEAD}<${tag} xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/${namespace}" count="1">${inner}</${tag}>`;
      const parts = {
        'xl/metadata.xml': [
          `${HEAD}<metadata xmlns="${MAIN}" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>`,
          `${OFFICE}sheetMetadata+xml`,
        ],
        'xl/richData/rdrichvalue.xml': [rich('rvData', 'richdata', '<rv s="0"><v>8</v><v>1</v></rv>'), 'application/vnd.ms-excel.rdrichvalue+xml'],
        'xl/richData/rdrichvaluestructure.xml': [rich('rvStructures', 'richdata', '<s t="_error"><k n="errorType" t="i"/><k n="subType" t="i"/></s>'), 'application/vnd.ms-excel.rdrichvaluestructure+xml'],
      };
      const MS = 'http://schemas.microsoft.com/office/2017/06/relationships';
      const buffer = await file('<c r="A1" t="e" vm="1"><v>#VALUE!</v></c>', {
        parts,
        bookRels: {
          rId4: [`${REL}/sheetMetadata`, 'metadata.xml'],
          rId5: [`${MS}/rdRichValue`, 'richData/rdrichvalue.xml'],
          rId6: [`${MS}/rdRichValueStructure`, 'richData/rdrichvaluestructure.xml'],
        },
      });
      const wb = await load(buffer);
      const kept = await write(wb);
      expect(kept.names).to.include('xl/richData/rdrichvalue.xml');
      expect(sheetText(kept, 'S')).to.include('vm="1"');

      const imageId = wb.addImage({buffer: PNG, extension: 'png'});
      wb.getWorksheet('S').getCell('B1').value = {error: '#VALUE!', imageId};
      const more = await write(wb);
      expect(more.names).to.include('xl/richData/richValueRel.xml');
      expect(more.text('xl/richData/rdrichvalue.xml').match(/<rv /g)).to.have.length(2);
      expect(cellOf(sheetText(more, 'S'), 'A1')).to.include('vm="1"');
      expect(cellOf(sheetText(more, 'S'), 'B1')).to.include('vm="2"');
    });
  });

  describe('formats', () => {
    it('reads the formats of money that have no code in the file', async () => {
      const ids = [5, 6, 7, 8, 41, 42, 43, 44];
      const xfs = ids.map(id => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('');
      const cells = ids.map((id, i) => `<c r="${'ABCDEFGH'[i]}1" s="${i + 1}"><v>1</v></c>`).join('');
      const wb = await load(await file(cells, {styles: stylesWith(xfs)}));
      const codes = wb.getWorksheet('S').getRow(1).values.length && ids.map((id, i) => wb.getWorksheet('S').getCell(1, i + 1).numFmt);
      expect(codes[0]).to.equal('"$"#,##0_);("$"#,##0)');
      expect(codes[3]).to.equal('"$"#,##0.00_);[Red]("$"#,##0.00)');
      expect(codes[6]).to.equal('_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)');
      const text = (await write(wb)).text('xl/styles.xml');
      expect(new Set(codes).size).to.equal(8);
      codes.forEach(code => expect(text).to.include(`formatCode="${code.replace(/"/g, '&quot;')}"`));
    });

    it('keeps the checkbox of a cell', async () => {
      const BAG = 'http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag';
      const styles = stylesWith(
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="${BAG}"><xfpb:xfComplement i="0"/></ext></extLst></xf>`
      );
      const buffer = await file('<c r="A1" s="1" t="b"><v>1</v></c>', {
        styles,
        bookRels: {rId4: ['http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag', 'featurePropertyBag/featurePropertyBag.xml']},
        parts: {
          'xl/featurePropertyBag/featurePropertyBag.xml': [
            `${HEAD}<FeaturePropertyBags xmlns="${BAG}"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag></FeaturePropertyBags>`,
            'application/vnd.ms-excel.featurepropertybag+xml',
          ],
        },
      });
      const wb = await load(buffer);
      const result = await write(wb);
      expect(result.text('xl/styles.xml')).to.include('<xfpb:xfComplement i="0"/>');
      expect(result.names).to.include('xl/featurePropertyBag/featurePropertyBag.xml');

      // in a workbook without the part, the number would mean nothing
      const other = new ExcelJS.Workbook();
      const cell = other.addWorksheet('S').getCell('A1');
      cell.value = true;
      cell.style = wb.getWorksheet('S').getCell('A1').style;
      expect((await write(other)).text('xl/styles.xml')).not.to.include('xfComplement');
    });

    it('keeps the direction of a data bar', async () => {
      const id = '{66666666-FFFF-4FFF-8FFF-000000000001}';
      const buffer = await file(
        `<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><conditionalFormatting sqref="A1:A9"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${id}</x14:id></ext></extLst></cfRule></conditionalFormatting><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="${id}"><x14:dataBar minLength="0" maxLength="100" direction="leftToRight"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>A1:A9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`
      );
      expect(await again(buffer)).to.include('direction="leftToRight"');
    });
  });

  describe('sheets', () => {
    it('keeps the columns and the panes', async () => {
      const buffer = await file(
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozenSplit"/><selection pane="bottomLeft"/></sheetView></sheetViews><sheetFormatPr defaultColWidth="0" defaultRowHeight="15"/><cols><col min="1" max="2" width="12" customWidth="1"/><col min="3" max="3" width="0" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'
      );
      const xml = await again(buffer);
      expect(xml).to.include('state="frozenSplit"').and.to.include('defaultColWidth="0"');
      expect(xml).to.match(/<col min="3" max="3" width="0"/);
    });

    it('keeps the cells that are selected in each part of a window', async () => {
      const paneOf = inner => `<sheetViews><sheetView workbookViewId="0">${inner}</sheetView></sheetViews><sheetData/>`;
      const one = '<pane ySplit="600" topLeftCell="A2"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/>';
      const many = '<pane xSplit="1350" ySplit="600" topLeftCell="B2"/><selection pane="topRight" activeCell="B1" sqref="B1"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/>';
      expect(await again(await file(paneOf(one)))).to.include(one);
      expect(await again(await file(paneOf(many)))).to.include(many);
    });

    it('knows the rules of a pivot table', async () => {
      const buffer = await file('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><conditionalFormatting pivot="1" sqref="A1:A9"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>10</formula></cfRule></conditionalFormatting>');
      const wb = await load(buffer);
      expect(wb.getWorksheet('S').conditionalFormattings[0]).to.include({ref: 'A1:A9', pivot: true});
      expect(sheetText(await write(wb), 'S')).to.include('<conditionalFormatting pivot="1" sqref="A1:A9">');
    });

    it('keeps the pictures of the theme', async () => {
      const text = `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Mine"><a:themeElements><a:fmtScheme name="Mine"><a:bgFillStyleLst><a:blipFill><a:blip xmlns:r="${REL}" r:embed="rId1"/></a:blipFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
      const buffer = await file('<c r="A1"><v>1</v></c>', {
        bookRels: {rId4: [`${REL}/theme`, 'theme/theme1.xml']},
        parts: {
          'xl/theme/theme1.xml': [text, 'application/vnd.openxmlformats-officedocument.theme+xml'],
          'xl/theme/_rels/theme1.xml.rels': rels({rId1: ['image', '../media/image1.png']}),
          'xl/media/image1.png': PNG,
        },
      });
      const result = await write(await load(buffer));
      expect(result.text('xl/theme/theme1.xml')).to.equal(text);
      expect(result.rels['xl/theme/theme1.xml'].rId1.part).to.equal('xl/media/image1.png');
    });

    it('says nothing of the height of the rows if the file does not', async () => {
      expect(await again(await file('<c r="A1"><v>1</v></c>'))).not.to.include('customHeight');
    });

    it('keeps a tip without a link', async () => {
      const buffer = await file('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><hyperlinks><hyperlink ref="A1" tooltip="only a tip"/></hyperlinks>');
      const wb = await load(buffer);
      expect(wb.getWorksheet('S').getCell('A1').value).to.equal(1);
      expect(sheetText(await write(wb), 'S')).to.include('<hyperlink ref="A1" tooltip="only a tip"/>');
    });

    it('reads the titles of a page without $', async () => {
      const buffer = await file('<c r="A1"><v>1</v></c>', {
        workbook: '<definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">S!A:B,S!1:4</definedName></definedNames>',
      });
      const wb = await load(buffer);
      expect(wb.getWorksheet('S').pageSetup).to.include({printTitlesRow: '1:4', printTitlesColumn: 'A:B'});
      expect((await write(wb)).text('xl/workbook.xml')).to.match(/Print_Titles"[^>]*>(?:&apos;)?S(?:&apos;)?!\$A:\$B,(?:&apos;)?S(?:&apos;)?!\$1:\$4</);
    });

    it('keeps the items of a list with a comma in one of them', async () => {
      const validation = `<dataValidation type="list" allowBlank="1" sqref="A1"><mc:AlternateContent xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac" xmlns:mc="${COMPATIBILITY}"><mc:Choice Requires="x12ac"><x12ac:list>1,"2,3"</x12ac:list></mc:Choice><mc:Fallback><formula1>"1,2,3"</formula1></mc:Fallback></mc:AlternateContent></dataValidation>`;
      const wb = await load(await file(`<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><dataValidations count="1">${validation}</dataValidations>`));
      const cell = wb.getWorksheet('S').getCell('A1');
      const quoted = result => sheetText(result, 'S').replace(/&quot;/g, '"');
      expect(cell.dataValidation).to.deep.include({formulae: ['"1,2,3"'], listItems: '1,"2,3"'});
      expect(quoted(await write(wb))).to.include('<x12ac:list>1,"2,3"</x12ac:list></mc:Choice><mc:Fallback><formula1>"1,2,3"</formula1></mc:Fallback>');
      // it is of other items
      cell.dataValidation = {...cell.dataValidation, formulae: ['"4,5"']};
      expect(quoted(await write(wb))).to.include('<formula1>"4,5"</formula1>').and.not.to.include('x12ac:list');
    });

    it('keeps the SVG of a picture, also in another workbook', async () => {
      const SVG = '<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>';
      const picture = x.picture(2, 'rId1').replace('r:embed="rId1"/>', 'r:embed="rId1"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId2"/></a:ext></a:extLst></a:blip>');
      const parts = {
        'xl/drawings/drawing1.xml': [x.drawing(x.anchor([1, 1], picture)), types.drawing],
        'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['image', '../media/image1.png'], rId2: ['image', '../media/image2.svg']}),
        'xl/media/image1.png': PNG,
        'xl/media/image2.svg': [SVG, 'image/svg+xml'],
      };
      const buffer = await file('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId1"/>', {
        parts,
        sheetRels: {rId1: ['drawing', '../drawings/drawing1.xml']},
      });
      const expectSvg = result => {
        const name = result.drawingOf('S');
        const [, id] = /svgBlip [^>]*r:embed="(\w+)"/.exec(result.text(name)) || [];
        expect(id, 'the SVG in the drawing').to.be.a('string');
        expect(result.text(result.rels[name][id].part)).to.equal(SVG);
      };
      const wb = await load(buffer);
      expectSvg(await write(wb));

      const other = new ExcelJS.Workbook();
      other.addImage({buffer: Buffer.concat([PNG, PNG]), extension: 'png'});
      other.addWorksheet('S').model = {...wb.getWorksheet('S').model, name: 'S', id: 1};
      expectSvg(await write(other));
    });

    ['two', 'one'].forEach(cells => {
      it(`keeps that a picture with ${cells} cell${cells === 'two' ? 's' : ''} is not locked and not printed, and is published`, async () => {
        const flags = '<xdr:clientData fLocksWithSheet="0" fPrintsWithSheet="0"/>';
        const anchor = cells === 'two' ? x.anchor([1, 1], x.picture(2, 'rId1')) : ONE_CELL(x.picture(2, 'rId1'));
        expect(anchor).to.include('<xdr:clientData/>');
        const buffer = await file('<drawing r:id="rId1"/>', {
          parts: {
            'xl/drawings/drawing1.xml': [x.drawing(anchor.replace('<xdr:clientData/>', flags).replace(/<xdr:pic[^>]*>/, '<xdr:pic fPublished="1">') + anchor), types.drawing],
            'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['image', '../media/image1.png']}),
            'xl/media/image1.png': PNG,
          },
          sheetRels: {rId1: ['drawing', '../drawings/drawing1.xml']},
        });
        const wb = await load(buffer);
        const flagsOf = result => result.text(result.drawingOf('S')).match(/<xdr:clientData[^>]*>/g);
        const result = await write(wb);
        expect(flagsOf(result)).to.deep.equal([flags, '<xdr:clientData/>']);
        expect(result.text(result.drawingOf('S')).match(/fPublished="1"/g)).to.have.length(1);

        const other = new ExcelJS.Workbook();
        other.addWorksheet('S').model = {...wb.getWorksheet('S').model, name: 'S', id: 1};
        expect(flagsOf(await write(other))).to.deep.equal([flags, '<xdr:clientData/>']);
      });
    });

    const PREFIXES = {
      'no prefix, as openpyxl writes them': xml =>
        xml
          .replace(/ xmlns:a="[^"]*"/, '')
          .replace(/<a:(\w+)/g, '<a:$1 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')
          .replace('xmlns:xdr=', 'xmlns=')
          .replace(/(<\/?)xdr:/g, '$1'),
      'other prefixes': xml =>
        xml.replace('xmlns:xdr=', 'xmlns:d=').replace('xmlns:a=', 'xmlns:q=').replace(/(<\/?)xdr:/g, '$1d:').replace(/(<\/?)a:/g, '$1q:'),
    };
    Object.keys(PREFIXES).forEach(kind => {
      it(`gives the pictures of a drawing with ${kind}, and keeps its chart`, async () => {
        const xml = PREFIXES[kind](x.drawing(x.anchor([1, 1], x.picture(2, 'rId1')) + x.anchor([9, 1], x.chartFrame(3, 'rId2'))));
        expect(xml).not.to.include('xdr:');
        const parts = {
          'xl/drawings/drawing1.xml': [xml, types.drawing],
          'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['image', '../media/image1.png'], rId2: ['chart', '../charts/chart1.xml']}),
          'xl/media/image1.png': PNG,
          'xl/charts/chart1.xml': [x.chart(), types.chart],
        };
        const wb = await load(await file('<drawing r:id="rId1"/>', {parts, sheetRels: {rId1: ['drawing', '../drawings/drawing1.xml']}}));
        const [picture, ...others] = wb.getWorksheet('S').getImages();
        expect(others).to.deep.equal([]);
        expect(picture.range.tl.nativeCol).to.equal(1);
        expect(wb.getImage(picture.imageId).buffer.equals(PNG)).to.equal(true);
        const result = await write(wb);
        const name = result.drawingOf('S');
        expect(result.follow(name, 'chart')).to.have.length(1);
        expect(result.follow(name, 'image')).to.have.length(1);
      });
    });

    it('reads a note whose elements declare their own prefix', async () => {
      const buffer = await file('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>', {
        sheetRels: {rId1: [`${REL}/comments`, '../comments1.xml']},
        parts: {
          'xl/comments1.xml': [
            `${HEAD}<comments xmlns="${MAIN}"><authors><d:author xmlns:d="${MAIN}">Somebody</d:author></authors><commentList><comment ref="A1" authorId="0"><text><d:r xmlns:d="${MAIN}"><rPr><b/><sz val="11"/></rPr><t>the note</t></d:r></text></comment></commentList></comments>`,
            `${OFFICE}comments+xml`,
          ],
        },
      });
      const {note} = (await load(buffer)).getWorksheet('S').getCell('A1');
      expect(note.author).to.equal('Somebody');
      expect(note.texts).to.deep.equal([{font: {bold: true, size: 11}, text: 'the note'}]);
    });

    it('keeps the shape of a note of LibreOffice, which says nothing of the text in it', async () => {
      const buffer = await file('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><legacyDrawing r:id="rId2"/>', {
        sheetRels: {rId1: [`${REL}/comments`, '../comments1.xml'], rId2: [`${REL}/vmlDrawing`, '../drawings/vmlDrawing1.vml']},
        parts: {
          'xl/comments1.xml': [
            `${HEAD}<comments xmlns="${MAIN}"><authors><author> </author></authors><commentList><comment ref="A1" authorId="0"><text><r><t>the note</t></r></text></comment></commentList></comments>`,
            `${OFFICE}comments+xml`,
          ],
          'xl/drawings/vmlDrawing1.vml': '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600l21600,21600l21600,xe"/><v:shape id="shape_0" fillcolor="#abcdef" type="#_x0000_t202" style="position:absolute;margin-left:81pt;margin-top:0pt;width:82pt;height:50pt;visibility:hidden"><v:fill o:detectmouseclick="t" color2="#00003f"/><v:stroke color="#3465a4" joinstyle="round" endcap="flat"/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 23, 0, 0, 2, 47, 3, 17</x:Anchor><x:AutoFill>False</x:AutoFill><x:TextVAlign>Top</x:TextVAlign><x:TextHAlign>Left</x:TextHAlign><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>',
        },
      });
      const result = await write(await load(buffer));
      const [name] = result.names.filter(part => part.endsWith('.vml'));
      expect(result.text(name)).to.include('<v:stroke color="#3465a4" joinstyle="round" endcap="flat"/>');
    });
  });

  // most tools that make one file of a program cannot read a private field, so they do not get that file
  it('keeps the parts of a ms of a date without the file that has private fields', () => {
    const script = `
      require('module').createRequire = undefined;
      const {excelToDate, dateToExcel} = require('./lib/utils/utils');
      const numbers = [45000.123456789012, 0.123456789012, 12.3456789012];
      const dates = numbers.map(number => excelToDate(number));
      const kept = dates.map(date => dateToExcel(date));
      dates.forEach(date => date.setSeconds(1, 1));
      const changed = dates.map(date => dateToExcel(date) === dateToExcel(new Date(date.getTime())));
      console.log(JSON.stringify([kept, changed]));`;
    const result = execFileSync(process.execPath, ['-e', script], {cwd: path.join(__dirname, '../..')});
    expect(JSON.parse(result)).to.deep.equal([[45000.123456789012, 0.123456789012, 12.3456789012], [true, true, true]]);
  });

  it('says at once that the engine of OXCEL_BINARY is not there', () => {
    const env = {...process.env, OXCEL_ENGINE: '', OXCEL_BINARY: path.join(__dirname, 'nothing.node')};
    expect(() => execFileSync(process.execPath, ['-e', "require('./excel')"], {cwd: path.join(__dirname, '../..'), env, stdio: 'pipe'})).to.throw();
  });

  // code that nobody uses takes time too, most of all in a process that opens one small file
  it('loads only the code that a plain file needs', () => {
    const script = `
      const ExcelJS = require('./excel');
      const has = name => Object.keys(require.cache).some(file => file.replace(/\\\\/g, '/').endsWith('/lib/' + name + '.js'));
      const early = has('xlsx/xlsx');
      const wb = new ExcelJS.Workbook();
      wb.addWorksheet('S').addRow([1, 'a', new Date(1.6e12)]);
      wb.xlsx.writeBuffer().then(async data => {
        const again = new ExcelJS.Workbook();
        await again.xlsx.load(data);
        again.getWorksheet('S').getRow(1).eachCell(cell => cell.value);
        await again.xlsx.writeBuffer();
        const names = ['xlsx/keep/usual-names', 'xlsx/keep/pivots', 'xlsx/cell-pictures', 'xlsx/control-characters', 'doc/former-names', 'utils/date-serial'];
        console.log(JSON.stringify([early, ...names.filter(has)]));
      });`;
    const result = execFileSync(process.execPath, ['-e', script], {
      cwd: path.join(__dirname, '../..'),
      env: {...process.env, OXCEL_ENGINE: '', OXCEL_BINARY: ''},
    });
    expect(JSON.parse(result)).to.deep.equal([false]);
  });

  it('does not load the code that makes files to read one', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').addRow([1, 'a']);
    const script = `
      const ExcelJS = require('./excel');
      const book = new ExcelJS.Workbook();
      book.xlsx.load(Buffer.from(process.argv[1], 'base64')).then(() => {
        const files = Object.keys(require.cache).map(file => file.replace(/\\\\/g, '/'));
        console.log(files.filter(file => /\\/lib\\/.*writer[.]js$/.test(file)).length, files.some(file => file.endsWith('/lib/xlsx/xlsx.js')));
      });`;
    const args = ['-e', script, Buffer.from(await wb.xlsx.writeBuffer()).toString('base64')];
    const result = execFileSync(process.execPath, args, {cwd: path.join(__dirname, '../..'), encoding: 'utf8'});
    expect(result.trim()).to.equal('0 true');
  });

  it('does not load the code that keeps parts to write a new workbook', () => {
    const script = `
      const ExcelJS = require('./excel');
      const book = new ExcelJS.Workbook();
      const has = name => Object.keys(require.cache).some(file => file.replace(/\\\\/g, '/').endsWith('/lib/xlsx/' + name + '.js'));
      book.addWorksheet('S').addRow([1, 'a']);
      book.xlsx.writeBuffer().then(async bytes => {
        const early = has('preserve-write');
        const again = new ExcelJS.Workbook();
        await again.xlsx.load(bytes);
        console.log(early, has('writer'), again.worksheets[0].getCell('B1').value);
      });`;
    const result = execFileSync(process.execPath, ['-e', script], {cwd: path.join(__dirname, '../..'), encoding: 'utf8'});
    expect(result.trim()).to.equal('false true a');
  });

  it('gives each row its own attributes when many are equal', async () => {
    // more than 64 rows, so that the ones that look alike are found
    const kinds = [
      ['ht="20" customHeight="1"', {height: 20, hidden: false, outlineLevel: 0}],
      ['ht="20" customHeight="1" hidden="1"', {height: 20, hidden: true, outlineLevel: 0}],
      ['outlineLevel="2"', {height: undefined, hidden: false, outlineLevel: 2}],
      ['outlineLevel="3"  hidden="true" ', {height: undefined, hidden: true, outlineLevel: 3}],
    ];
    let rows = '';
    for (let r = 1; r <= 400; r++) {
      const [text] = kinds[r % 4];
      rows += `<row ${r % 7 ? `r="${r}" ${text}` : `${text} r="${r}"`}><c r="A${r}"><v>${r}</v></c></row>`;
    }
    const wb = await load(await pack(small(`<sheetData>${rows}</sheetData>`)));
    const ws = wb.worksheets[0];
    for (let r = 1; r <= 400; r++) {
      const {height, hidden, outlineLevel} = ws.getRow(r);
      expect({height, hidden, outlineLevel}, `row ${r}`).to.deep.equal(kinds[r % 4][1]);
    }
    // a change to one of them is not a change to the others
    ws.getRow(4).height = 50;
    expect(ws.getRow(8).height).to.equal(20);
  });

  it('does not keep the text of a file for one shared formula of it', () => {
    const script = `
      const ExcelJS = require('./excel');
      const JSZip = require('jszip');
      require('v8').setFlagsFromString('--expose-gc');
      const gc = process.versions.bun ? () => Bun.gc(true) : require('vm').runInNewContext('gc');
      const used = () => { gc(); return process.memoryUsage().heapUsed / 1e6; };
      const part = 'xl/worksheets/sheet1.xml';
      (async () => {
        const wb = new ExcelJS.Workbook();
        wb.addWorksheet('S').getCell('A1').value = 1;
        const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
        const xml = await zip.file(part).async('string');
        const long = 'x'.repeat(3000);
        const open = async n => {
          let rows = '<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1+' + n + '+LEN("abc")</f><v>1</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>1</v></c></row>';
          for (let r = 3; r < 300; r++) rows += '<row r="' + r + '"><c r="A' + r + '"><f>LEN("' + n + long + '")</f><v>1</v></c></row>';
          zip.file(part, xml.replace(/<sheetData>.*<[/]sheetData>/s, '<sheetData>' + rows + '</sheetData>'));
          const book = new ExcelJS.Workbook();
          await book.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
          return book.worksheets[0].getCell('A2').formula;
        };
        const formula = await open(100);
        const before = used();
        for (let n = 101; n < 121; n++) await open(n);
        console.log(JSON.stringify([formula, used() - before]));
      })();
    `;
    const [formula, left] = JSON.parse(execFileSync(process.execPath, ['-e', script], {cwd: path.join(__dirname, '../..')}));
    expect(formula).to.equal('B2+100+LEN("abc")');
    // each file has 0.9 MB of formulas, and all of them stayed
    expect(left).to.be.below(6);
  });
});
