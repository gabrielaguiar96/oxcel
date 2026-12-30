// The old .xls. Only the Rust engine reads it, and the others must say so
const fs = require('fs');
const os = require('os');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');
const make = require('./xls-formats');
const fuzz = require('../../scripts/fuzz-xls');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const FILE = path.join(__dirname, 'data/formats.xls');

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};

const failure = async bytes => {
  try {
    await load(bytes);
  } catch (error) {
    return error.message;
  }
  return 'no error';
};

const {u8, u16, u32, f64, cat, record} = X;
const sheetOf = async (records, more) => (await load(X.file(records, more))).worksheets[0];

describe('the .xls of Excel 97 to 2003', () => {
  if (!engine || engine.name !== 'rust') {
    it('says why this engine does not read it', async () => {
      const message = await failure(fs.readFileSync(FILE));
      expect(message).to.match(/^This is an old \.xls file, or it has a password\. Only the Rust engine of oxcel reads an \.xls, and this process uses (the JavaScript engine|the original ExcelJS code)/);
    });
    return;
  }

  describe('a workbook with much formatting', () => {
    const expected = make(ExcelJS);
    let actual;
    let saved;
    before(async () => {
      actual = new ExcelJS.Workbook();
      await actual.xlsx.readFile(FILE);
      saved = await load(await actual.xlsx.writeBuffer());
    });

    const plain = object => object && JSON.parse(JSON.stringify(object));
    const color = side => (side && side.color && side.color.argb) || 'none';
    // each column of the first sheet is for one thing
    const compare = (col, count, look) => {
      it(`has the same ${look.name}`, () => {
        for (let row = 1; row <= count; row++) {
          const [a, b, c] = [actual, expected, saved].map(workbook => look(workbook.getWorksheet('Formats').getCell(row, col)));
          expect(a, `row ${row}`).to.deep.equal(b);
          expect(c, `row ${row} once saved as .xlsx`).to.deep.equal(b);
        }
      });
    };
    compare(1, 13, function numFmt(cell) {
      return cell.numFmt;
    });
    compare(2, 16, function border(cell) {
      return ['left', 'right', 'top', 'bottom', 'diagonal'].map(name => {
        const side = cell.border && cell.border[name];
        return side && [side.style, color(side), !!side.up, !!side.down];
      });
    });
    compare(3, 5, function fill({fill: {pattern, fgColor}}) {
      return [pattern, fgColor.argb];
    });
    compare(5, 10, function alignment(cell) {
      return plain(cell.alignment);
    });

    it('has the same fonts', () => {
      for (let row = 1; row <= 11; row++) {
        const [a, b] = [actual, expected].map(workbook => workbook.getWorksheet('Formats').getCell(row, 4).font);
        const names = ['name', 'size', 'bold', 'italic', 'underline', 'strike', 'vertAlign'];
        names.forEach(name => expect(a[name], `row ${row} ${name}`).to.equal(b[name]));
        expect(color(a).replace('none', 'FF000000')).to.equal(color(b).replace('none', 'FF000000'));
      }
    });

    it('has the same values', () => {
      const [a, b, c] = [actual, expected, saved].map(workbook => workbook.getWorksheet('Formats'));
      const {richText} = a.getCell('F1').value;
      expect(richText.map(({text}) => text)).to.deep.equal(['plain ', 'bold', ' itálico \u{1F600}']);
      expect(richText[1].font).to.include({bold: true, size: 12, name: 'Arial'});
      expect(richText[1].font.color).to.deep.equal({argb: 'FFFF0000'});
      ['F2', 'F4', 'F5', 'G10', 'A1', 'B1'].forEach(address => {
        expect(a.getCell(address).value, address).to.deep.equal(b.getCell(address).value);
        expect(c.getCell(address).value, `${address} once saved`).to.deep.equal(b.getCell(address).value);
      });
      expect(a.getCell('F5').protection).to.deep.equal({locked: false, hidden: true});
    });

    it('has the same rows, columns and merges', () => {
      const [a, b] = [actual, expected].map(workbook => workbook.getWorksheet('Formats'));
      [1, 2, 3, 4, 5, 6].forEach(col => expect(a.getColumn(col).width).to.be.closeTo(b.getColumn(col).width, 0.1));
      expect(a.getColumn(8).hidden).to.equal(true);
      expect(a.getColumn(7).hidden).to.equal(false);
      expect(a.getColumn(10).outlineLevel).to.equal(1);
      expect(a.getRow(3).height).to.equal(33);
      expect(a.getRow(30).height).to.be.closeTo(51, 0.6);
      expect(a.getRow(5).hidden).to.equal(true);
      expect(a.getRow(7).outlineLevel).to.equal(1);
      expect(a.model.merges).to.deep.equal(['G10:J12', 'G14:G16']);
      expect(a.getCell('H11').master.address).to.equal('G10');
    });

    it('has the same paper, names and states', () => {
      const [a, , c] = [actual, expected, saved].map(workbook => workbook.getWorksheet('Formats'));
      [a, c].forEach(sheet => {
        expect(sheet.pageSetup).to.include({orientation: 'landscape', paperSize: 9, fitToPage: true, fitToHeight: 0});
        expect(sheet.pageSetup).to.include({horizontalCentered: true, printTitlesRow: '1:2', printArea: 'A1:F20'});
        ['left', 'right', 'top', 'bottom'].forEach((side, i) => {
          expect(sheet.pageSetup.margins[side]).to.be.closeTo(0.5 + i / 10, 0.01);
        });
        expect(sheet.properties.tabColor).to.deep.equal({argb: 'FFFF0000'});
      });
      [actual, saved].forEach(workbook => {
        expect(workbook.worksheets.map(({name, state}) => [name, state])).to.deep.equal([['Formats', 'visible'], ['Hidden one', 'hidden'], ["Joe's", 'visible']]);
        expect(workbook.definedNames.getRanges('Area').ranges).to.deep.equal(['Formats!$A$1:$C$5']);
        expect(workbook.definedNames.getRanges('Tax').ranges).to.deep.equal(["'Joe''s'!$A$1"]);
      });
    });

    it('has the same formulas', () => {
      const [a, b, c] = [actual, expected, saved].map(workbook => workbook.getWorksheet("Joe's"));
      for (let row = 1; row <= 17; row++) {
        const {formula} = b.getCell(row, 2);
        expect(a.getCell(row, 2).formula).to.equal(formula);
        expect(c.getCell(row, 2).formula).to.equal(formula);
      }
    });

    it('has nothing to warn about', () => {
      expect(actual.warnings).to.deep.equal([]);
    });

    it('reads a file, a stream, a Buffer, a Uint8Array and an ArrayBuffer', async () => {
      const bytes = fs.readFileSync(FILE);
      const all = [bytes, new Uint8Array(bytes), bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.length)];
      const workbooks = await Promise.all(all.map(each => load(each)));
      const workbook = new ExcelJS.Workbook();
      workbooks.push(await workbook.xlsx.read(fs.createReadStream(FILE)));
      workbooks.forEach(each => expect(each.getWorksheet('Formats').getCell('G10').value).to.equal('merged'));
    });
  });

  describe('which files are an .xls', () => {
    it('an .xlsx with the name .xls is still an .xlsx', async () => {
      const file = path.join(os.tmpdir(), `oxcel-${process.pid}.xls`);
      const workbook = new ExcelJS.Workbook();
      workbook.addWorksheet('new').getCell('A1').value = 'not old';
      await workbook.xlsx.writeFile(file);
      const other = new ExcelJS.Workbook();
      await other.xlsx.readFile(file);
      fs.unlinkSync(file);
      expect(other.getWorksheet('new').getCell('A1').value).to.equal('not old');
      expect(other.warnings).to.deep.equal([]);
    });

    it('other files give an error', async () => {
      expect(await failure(X.container({Workbook: null}))).to.match(/^The \.xls file is damaged/);
      expect(await failure(X.container({WordDocument: Buffer.alloc(10)}))).to.match(/not a workbook of Excel/);
      expect(await failure(X.container({EncryptionInfo: Buffer.alloc(9), EncryptedPackage: Buffer.alloc(9)}))).to.match(/has a password/);
      expect(await failure(X.container({Workbook: cat(record(0x409, u16(0, 0x10)), X.EOF)}))).to.match(/Excel 4\.0 or older/);
    });

    it('a workbook with a password gives an error', async () => {
      const globals = [record(0x2f, u16(1, 1, 1), Buffer.alloc(48))];
      expect(await failure(X.file([], {globals}))).to.match(/has a password/);
    });

    it('a sheet keeps its name, also one that a new sheet may not have', async () => {
      const workbook = await load(X.container({Workbook: X.stream({sheets: [{name: 'History', records: []}]})}));
      expect(workbook.worksheets[0].name).to.equal('History');
    });

    it('the option ignoreNodes works', async () => {
      const records = [X.number(0, 0, 1), X.number(1, 1, 1), record(0xe5, u16(1, 0, 1, 0, 1))];
      const workbook = await load(X.file(records), {ignoreNodes: ['mergeCells']});
      expect(workbook.worksheets[0].model.merges).to.deep.equal([]);
      const other = await load(X.file(records), {ignoreNodes: ['sheetData']});
      expect(other.worksheets[0].getCell('B2').value).to.equal(null);
    });
  });

  describe('formatting', () => {
    const PATTERNS = ['solid', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625'];

    it('reads the patterns and the colors of the palette', async () => {
      // the colors 10 and 63, and the last one is of the file
      const styles = PATTERNS.map((_, i) => X.xf({lines: [0, (i + 1) << 26, 10 | (63 << 7)]}));
      const palette = Array.from({length: 56}, (_, i) => (i === 55 ? 0x563412 : 0xff));
      const globals = [X.font('Arial'), record(0x92, u16(56), u32(...palette)), ...styles];
      const sheet = await sheetOf(PATTERNS.map((_, i) => X.number(i, 0, 1, i)), {globals});
      PATTERNS.forEach((pattern, i) => {
        expect(sheet.getCell(i + 1, 1).fill).to.deep.equal({type: 'pattern', pattern, fgColor: {argb: 'FFFF0000'}, bgColor: {argb: 'FF123456'}});
      });
    });

    it('reads the alignment', async () => {
      const list = [
        [{align: 0x37}, {horizontal: 'distributed', vertical: 'justify'}],
        [{align: 0x4d}, {horizontal: 'justify', vertical: 'distributed', wrapText: true}],
        [{align: 0xb7}, {horizontal: 'distributed', vertical: 'justify', justifyLastLine: true}],
        [{align: 0x06}, {horizontal: 'centerContinuous', vertical: 'top'}],
        [{align: 0x2d20}, {textRotation: 45}],
        [{align: 0x8720}, {textRotation: -45}],
        [{align: 0x5a20}, {textRotation: 90}],
        [{align: 0xff20}, {textRotation: 'vertical'}],
        [{align: 0x21, indent: 0x93}, {horizontal: 'left', indent: 3, shrinkToFit: true, readingOrder: 'rtl'}],
      ];
      const globals = [X.font('Arial'), ...list.map(([style]) => X.xf(style))];
      const sheet = await sheetOf(list.map((_, i) => X.number(i, 0, 1, i)), {globals});
      const saved = await load(await sheet.workbook.xlsx.writeBuffer());
      [sheet, saved.worksheets[0]].forEach(({_rows: rows}) =>
        list.forEach(([, alignment], i) => expect(rows[i].getCell(1).alignment).to.deep.equal(alignment))
      );
    });

    it('reads the apostrophe before a text', async () => {
      const globals = [X.font('Arial'), X.xf(), X.xf({flags: 9})];
      const sheet = await sheetOf([X.label(0, 0, '1'), X.label(1, 0, '1', 1)], {globals});
      const saved = await load(await sheet.workbook.xlsx.writeBuffer());
      [sheet, saved.worksheets[0]].forEach(one => {
        expect(one.getCell('A1').quotePrefix).to.equal(undefined);
        expect(one.getCell('A2').quotePrefix).to.equal(true);
      });
    });

    it('the family of a font is one that an .xlsx can have', async () => {
      const font = family => {
        const bytes = X.font('Arial');
        bytes[4 + 11] = family;
        return bytes;
      };
      const families = [2, 0x12, 0x22, 6, 0xff, 0];
      // there is no font with the number 4
      const globals = [...families.map(font), ...families.map((_, i) => X.xf({font: i > 3 ? i + 1 : i}))];
      const sheet = await sheetOf(families.map((_, i) => X.number(i, 0, 1, i)), {globals});
      expect(families.map((_, i) => sheet.getCell(i + 1, 1).font.family)).to.deep.equal([2, 1, 2, undefined, undefined, undefined]);
    });

    it('reads fonts with a size and a line of their own', async () => {
      const globals = [X.font('Arial', {height: 210, underline: 0x21}), X.font('Arial', {underline: 0x22, weight: 700, flags: 10, color: 10}), X.xf(), X.xf({font: 1})];
      const sheet = await sheetOf([X.number(0, 0, 1), X.number(1, 0, 1, 1)], {globals});
      expect(sheet.getCell('A1').font).to.include({size: 10.5, underline: 'singleAccounting'});
      expect(sheet.getCell('A2').font).to.deep.equal({name: 'Arial', size: 10, bold: true, italic: true, strike: true, underline: 'doubleAccounting', color: {argb: 'FFFF0000'}});
    });

    it('reads the default font, and changes the style of one cell without the others', async () => {
      const globals = [X.font('Verdana', {height: 180}), X.font('Arial', {weight: 700}), X.xf(), X.xf({font: 1})];
      const sheet = await sheetOf([X.number(0, 0, 1, 1), X.number(1, 0, 1, 1)], {globals});
      expect(sheet.workbook.defaultFont).to.deep.equal({name: 'Verdana', size: 9});
      expect(sheet.getCell('C9').font).to.equal(undefined);
      expect(sheet.getCell('C9').effectiveFont).to.include({name: 'Verdana', size: 9});
      sheet.getCell('A1').numFmt = '0.00';
      expect(sheet.getCell('A1').style).to.deep.equal({font: {name: 'Arial', size: 10, bold: true}, numFmt: '0.00'});
      expect(sheet.getCell('A2').style).to.deep.equal({font: {name: 'Arial', size: 10, bold: true}});
    });

    it('reads frozen and split panes, the zoom and the direction', async () => {
      const window = flags => record(0x23e, u16(flags, 0, 0, 64, 0, 0, 0), u32(0));
      const selection = pane => record(0x1d, u8(pane), u16(4, 2, 0, 1, 4, 4), u8(2, 2));
      const sheets = [
        {name: 'frozen', records: [window(0x4c), record(0xa0, u16(17, 20)), record(0x41, u16(1, 2, 2, 1), u8(0, 0)), selection(0)]},
        {name: 'split', records: [window(0x36), record(0x41, u16(0, 2000, 7, 0), u8(2, 0)), selection(2)]},
        {name: 'normal', records: [window(0x36), selection(3)]},
      ];
      const workbook = await load(X.container({Workbook: X.stream({sheets})}));
      const saved = await load(await workbook.xlsx.writeBuffer());
      [workbook, saved].forEach(({worksheets: [a, b, c]}) => {
        const frozen = {state: 'frozen', xSplit: 1, ySplit: 2, topLeftCell: 'B3', zoomScale: 85, showGridLines: false, rightToLeft: true};
        expect(a.views[0]).to.include(frozen);
        expect(a.views[0].activeCell).to.equal('C5');
        expect(b.views[0]).to.include({state: 'split', ySplit: 2000, topLeftCell: 'A8', activePane: 'bottomLeft'});
        expect(c.views[0]).to.include({state: 'normal', zoomScale: 100, showGridLines: true, activeCell: 'C5'});
      });
    });

    it('reads links to a page, a file and a cell', async () => {
      const CLASS = Buffer.from('d0c9ea79f9bace118c8200aa004ba90b', 'hex');
      const URL = Buffer.from('e0c9ea79f9bace118c8200aa004ba90b', 'hex');
      const FILE_LINK = Buffer.from('0303000000000000c000000000000046', 'hex');
      const wide = text => Buffer.from(`${text}\0`, 'utf16le');
      const link = (row, flags, ...rest) => record(0x1b8, u16(row, row, 0, 0), CLASS, u32(2, flags), ...rest);
      const place = "'My sheet'!B2";
      const sheet = await sheetOf([
        ...[0, 1, 2, 3].map(row => X.label(row, 0, `link ${row}`)),
        link(0, 3, URL, u32(wide('https://example.com/é').length), wide('https://example.com/é')),
        link(1, 1, FILE_LINK, u16(1), u32(9), Buffer.from('file.xls\0'), Buffer.alloc(24), u32(0)),
        link(2, 8, u32(place.length + 1), wide(place)),
        // it is cut
        link(3, 3, URL, u32(1000)),
      ]);
      expect(sheet.getCell('A1').value).to.deep.equal({text: 'link 0', hyperlink: 'https://example.com/é'});
      expect(sheet.getCell('A2').value).to.deep.equal({text: 'link 1', hyperlink: '..\\file.xls'});
      expect(sheet.getCell('A3').value).to.deep.equal({text: 'link 2', hyperlink: `#${place}`});
      expect(sheet.getCell('A4').value).to.equal('link 3');
      expect(sheet.workbook.warnings[0]).to.include({feature: 'hyperlinks', count: 1});
    });
  });

  describe('values', () => {
    const formats = [X.font('Arial'), X.format(164, 'dd/mm/yyyy'), X.xf(), X.xf({format: 164})];

    it('reads each kind of record', async () => {
      const sheet = await sheetOf(
        [
          X.number(0, 0, 0.1),
          // 5, 1.23 and 1.5 in 30 bits
          record(0x27e, u16(0, 1, 0), u32((5 << 2) | 2)),
          record(0xbd, u16(0, 2, 0), u32((123 << 2) | 3), u16(0), u32(0x3ff80000), u16(3)),
          record(0x27e, u16(0, 4, 0), u32((-7 << 2) | 2)),
          record(0x205, u16(1, 0, 0), u8(1, 0)),
          record(0x205, u16(1, 1, 0), u8(42, 1)),
          X.label(1, 2, 'žluť \u{1F600}'),
          X.shared(1, 3, 1),
          record(0xbe, u16(2, 0, 0, 0, 1)),
        ],
        {after: [record(0xfc, u32(2, 2), X.text16('zero'), X.text16('one & <two>'))]}
      );
      expect(sheet.getRow(1).values.slice(1)).to.deep.equal([0.1, 5, 1.23, 1.5, -7]);
      expect(sheet.getRow(2).values.slice(1)).to.deep.equal([true, {error: '#N/A'}, 'žluť \u{1F600}', 'one & <two>']);
      expect(sheet.getCell('A3').value).to.equal(null);
    });

    it('reads the results of formulas', async () => {
      const one = cat(u8(0x1e), u16(1));
      const special = (...bytes) => cat(u8(...bytes), u8(0, 0, 0, 0, 0, 0).subarray(bytes.length), u16(0xffff));
      const sheet = await sheetOf(
        [
          X.formula(0, 0, one, {result: 45351.5, style: 1}),
          X.formula(1, 0, one, {result: special(0, 0, 0), style: 1}),
          record(0x207, X.text16('a & b &amp;')),
          X.formula(2, 0, one, {result: special(1, 0, 1)}),
          X.formula(3, 0, one, {result: special(2, 0, 7)}),
          X.formula(4, 0, one, {result: special(3, 0, 0), style: 1}),
        ],
        {globals: formats}
      );
      expect([1, 2, 3, 4, 5].map(row => sheet.getCell(row, 1).result)).to.deep.equal([
        new Date(Date.UTC(2024, 1, 29, 12)),
        'a & b &amp;',
        true,
        {error: '#DIV/0!'},
        '',
      ]);
      expect(sheet.getCell('A1').formula).to.equal('1');
    });

    // Excel shows 1900-02-28 for 59, and has a day 60 that never was
    it('reads the first days of 1900', async () => {
      const values = [1, 59, 61];
      const one = cat(u8(0x1e), u16(1));
      const formulas = values.map((result, row) => X.formula(row, 1, one, {result, style: 1}));
      const sheet = await sheetOf([...values.map((value, row) => X.number(row, 0, value, 1)), ...formulas], {globals: formats});
      const days = ['1900-01-01', '1900-02-28', '1900-03-01'].map(day => new Date(day));
      expect([1, 2, 3].map(row => sheet.getCell(row, 1).value)).to.deep.equal(days);
      expect([1, 2, 3].map(row => sheet.getCell(row, 2).result)).to.deep.equal(days);
    });

    it('reads dates from 1900 and from 1904', async () => {
      const records = [X.number(0, 0, 40000, 1), X.number(1, 0, 40000)];
      const a = await sheetOf(records, {globals: formats});
      expect(a.getCell('A1').value).to.deep.equal(new Date(Date.UTC(2009, 6, 6)));
      expect(a.getCell('A2').value).to.equal(40000);
      const b = await load(X.file(records, {globals: [record(0x22, u16(1)), ...formats]}));
      expect(b.properties.date1904).to.equal(true);
      expect(b.worksheets[0].getCell('A1').value).to.deep.equal(new Date(Date.UTC(2013, 6, 7)));
      const again = await load(await b.xlsx.writeBuffer());
      expect(again.worksheets[0].getCell('A1').value).to.deep.equal(new Date(Date.UTC(2013, 6, 7)));
    });

    it('reads the day of a data validation, from 1900 and from 1904', async () => {
      // the type is a date, and the operator is >
      const flags = 4 + 0x100 + (4 << 20); // eslint-disable-line no-bitwise
      const none = Buffer.from([1, 0, 0, 0]);
      const rule = record(0x1be, X.u32(flags), none, none, none, none, u16(3, 0), Buffer.from([0x1e]), u16(40000), u16(0, 0), u16(1, 0, 0, 0, 0));
      const records = [X.number(0, 0, 1), record(0x1b2, u16(0), X.u32(0, 0, 0xffffffff, 1)), rule];
      for (const [first, day] of [[0, new Date(Date.UTC(2009, 6, 6))], [1, new Date(Date.UTC(2013, 6, 7))]]) {
        const workbook = await load(X.file(records, {globals: [record(0x22, u16(first)), ...formats]}));
        const formulaeOf = wb => wb.worksheets[0].getCell('A1').dataValidation.formulae;
        expect(formulaeOf(workbook)).to.deep.equal([day]);
        const buffer = await workbook.xlsx.writeBuffer();
        const sheet = await (await JSZip.loadAsync(buffer)).file('xl/worksheets/sheet1.xml').async('string');
        expect(sheet).to.include('<formula1>40000</formula1>');
        expect(formulaeOf(await load(buffer))).to.deep.equal([day]);
      }
    });

    // calamine issue 883: the letters of a currency or a unit are no date
    const DATES = {
      '#,##0.00 [$EUR]': false,
      '#,##0.00\\ "EUR"': false,
      '#,##0.00 EUR': false,
      'GBP #,##0.00': false,
      '#,##0 BRL': false,
      '0.0 kg': false,
      '#,##0\\ \\M\\X\\N': false,
      '0\\d': false,
      '0 "days"': false,
      '[Red]0.00': false,
      '[$-409]d-mmm-yy': true,
      '[h]:mm:ss': true,
      'h:mm AM/PM': true,
      'mm:ss.00': true,
      'yyyy\\-mm\\-dd;@': true,
      '@': false,
      '0.00E+00': false,
      '0;"d"': false,
    };
    it('knows which number formats are for dates, also once saved', async () => {
      const list = Object.keys(DATES);
      const globals = [X.font('Arial'), ...list.map((text, i) => X.format(164 + i, text)), ...list.map((text, i) => X.xf({format: 164 + i}))];
      const workbook = await load(X.file(list.map((text, i) => X.number(i, 0, 100.5, i)), {globals}));
      const saved = await load(await workbook.xlsx.writeBuffer());
      list.forEach((text, i) => {
        [workbook, saved].forEach(each => {
          const {value} = each.worksheets[0].getCell(i + 1, 1);
          expect(value instanceof Date, text).to.equal(DATES[text]);
        });
      });
    });

    it('leaves out the end of a number format that is cut, for Excel repairs a file with it', async () => {
      const list = {'0 _': '0 ', '#,##0;-* "-" _D_': '#,##0;-* "-" _D', '0*': '0', '0;[Re': '0', '0.0_)': '0.0_)'};
      const texts = Object.keys(list);
      const globals = [X.font('Arial'), ...texts.map((text, i) => X.format(164 + i, text)), ...texts.map((text, i) => X.xf({format: 164 + i}))];
      const sheet = await sheetOf(texts.map((text, i) => X.number(i, 0, 1, i)), {globals});
      expect(texts.map((text, i) => sheet.getCell(i + 1, 1).numFmt)).to.deep.equal(Object.values(list));
    });

    it('reads a number format with one character less than it says', async () => {
      const cut = record(0x41e, u16(164), u16(6, 0).subarray(0, 3), Buffer.from('0.000'));
      const sheet = await sheetOf([X.number(0, 0, 1)], {globals: [X.font('Arial'), cut, X.xf({format: 164})]});
      expect(sheet.getCell('A1').numFmt).to.equal('0.000');
    });

    it('reads a text that goes on in other records', async () => {
      const long = 'abc'.repeat(2000);
      const list = cat(u32(3, 3), u16(6000), u8(0), Buffer.from(long.slice(0, 5000)));
      const more = record(0x3c, u8(1), Buffer.from(`${long.slice(5000, 5999)}\u{1F600}`.slice(0, 1000), 'utf16le'));
      const rest = record(0x3c, X.text16('next'), X.text16('last'));
      const sheet = await sheetOf([X.shared(0, 0, 0), X.shared(1, 0, 1), X.shared(2, 0, 2)], {after: [record(0xfc, list), more, rest]});
      expect(sheet.getCell('A1').value.slice(0, 5999)).to.equal(long.slice(0, 5999));
      expect(sheet.getCell('A2').value).to.equal('next');
      expect(sheet.getCell('A3').value).to.equal('last');
    });

    it('puts cells in order, and the last one of a place counts', async () => {
      const sheet = await sheetOf([X.number(5, 5, 1), X.number(0, 3, 2), X.number(5, 5, 3), X.number(5, 0, 4)]);
      expect(sheet.getCell('F6').value).to.equal(3);
      expect(sheet.getCell('D1').value).to.equal(2);
      expect(sheet.getRow(6).values).to.deep.equal([undefined, 4, undefined, undefined, undefined, undefined, 3].slice(0, 7));
    });

    it('reads a workbook of Excel 5.0, with the characters of its country', async () => {
      const font = record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, 5), Buffer.from('Arial'));
      const xf = record(0xe0, u16(0, 0, 1, 0x20), u32(0, 0));
      const label = record(0x204, u16(0, 0, 0, 6), Buffer.from('cff0e8e2e5f2', 'hex'));
      // =A1+B$2: here the row has the bits for what is relative
      const formula = X.formula(1, 0, cat(u8(0x44), u16(0xc000), u8(0), u8(0x44), u16(0x4001), u8(1), u8(3)));
      const workbook = await load(
        X.container({
          Book: X.stream({
            version: 0x500,
            globals: [record(0x42, u16(1251)), font, xf],
            sheets: [{name: 'Old', records: [label, formula]}],
          }),
        })
      );
      const sheet = workbook.getWorksheet('Old');
      expect(sheet.getCell('A1').value).to.equal('Привет');
      expect(sheet.getCell('A2').formula).to.equal('A1+B$2');
      expect(sheet.getCell('A1').font).to.include({name: 'Arial', size: 10});
    });

    it('reads the lists in a formula of Excel 5.0, that has the size of one in another way', async () => {
      const font = record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, 5), Buffer.from('Arial'));
      const tokens = cat(u8(0x60), Buffer.alloc(7));
      const one = n => cat(u8(1), f64(n));
      const text = cat(u8(2, 3), Buffer.from('two'));
      const records = [
        X.formula(0, 0, tokens, {extra: cat(u8(2), u16(2), one(1), text, one(3), one(4))}),
        // 256 columns
        X.formula(1, 0, tokens, {extra: cat(u8(0), u16(1), ...Array(256).fill(one(7)))}),
        X.formula(2, 0, tokens, {extra: cat(u8(1), u16(0)), result: 5}),
      ];
      const workbook = await load(
        X.container({
          Book: X.stream({version: 0x500, globals: [font, record(0xe0, u16(0, 0, 1, 0x20), u32(0, 0))], sheets: [{name: 'Old', records}]}),
        })
      );
      expect(workbook.warnings.map(({feature, count}) => [feature, count])).to.deep.equal([['formulas', 1]]);
      const sheet = workbook.getWorksheet('Old');
      expect(sheet.getCell('A1').formula).to.equal('{1,"two";3,4}');
      expect(sheet.getCell('A2').formula).to.equal(`{${Array(256).fill(7).join()}}`);
      expect(sheet.getCell('A3').value).to.equal(5);
    });
  });

  describe('formulas', () => {
    const relative = (row, col) => cat(u8(0x4c), u16(row, (col & 0xff) | 0xc000));

    it('writes a shared formula for each cell', async () => {
      const link = X.cat(u8(1), u16(0, 1));
      const sheet = await sheetOf([
        X.formula(0, 1, link, {result: 2}),
        record(0x4bc, u16(0, 2), u8(1, 1, 0, 3), u16(8), relative(0, -1), u8(0x1e), u16(2), u8(5).subarray(0, 0)),
        X.formula(1, 1, link, {result: 4}),
      ]);
      // the last bytes of this formula are missing, so there is only the value
      expect(sheet.getCell('B1').value).to.equal(2);
      const good = await sheetOf([
        X.formula(0, 1, link, {result: 2}),
        record(0x4bc, u16(0, 2), u8(1, 1, 0, 3), u16(9), relative(0, -1), u8(0x1e), u16(2), u8(5)),
        X.formula(1, 1, link, {result: 4}),
        X.formula(2, 1, link, {result: 6}),
      ]);
      expect([1, 2, 3].map(row => good.getCell(row, 2).formula)).to.deep.equal(['A1*2', 'A2*2', 'A3*2']);
      expect(good.getCell('B3').result).to.equal(6);
    });

    it('gives the formula of an array to its first cell', async () => {
      const link = cat(u8(1), u16(0, 0));
      const workbook = await load(
        X.file([
          X.formula(0, 0, link, {result: 1}),
          record(0x221, u16(0, 1), u8(0, 0), u16(0), u32(0), u16(3), u8(0x1e), u16(7)),
          X.formula(1, 0, link, {result: 2}),
        ])
      );
      expect(workbook.worksheets[0].getCell('A1').value).to.deep.equal({formula: '7', result: 1, shareType: 'array', ref: 'A1:A2'});
      expect(workbook.worksheets[0].getCell('A2').value).to.equal(2);
      expect(workbook.warnings).to.deep.equal([]);
    });

    // LibreOffice gives a copy of an array of one cell the place of the one it is a copy of
    it('gives a copy of an array of one cell its formula, with its own places', async () => {
      const link = cat(u8(1), u16(1, 1));
      // B2 is SUM(($A$1:$A$3=$A2)*(B$1:B$3)), and it is one cell
      const area = (left, flags) => cat(u8(0x65), u16(0, 2, left | flags, left | flags));
      const tokens = cat(area(0, 0), u8(0x64), u16(1, 0x8000), u8(0x0b, 0x15), area(1, 0x4000), u8(0x15, 5, 0x19, 0x10), u16(0));
      const array = range => record(0x221, u16(range[0], range[1]), u8(range[2], range[3]), u16(0), u32(0), u16(tokens.length), tokens);
      const read = range => load(X.file([X.formula(1, 1, link, {result: 1}), array(range), X.formula(2, 2, link, {result: 5}), X.formula(3, 3, cat(u8(1), u16(2, 2)), {result: 9})]));
      const workbook = await read([1, 1, 1, 1]);
      const [sheet] = workbook.worksheets;
      expect(sheet.getCell('B2').value).to.deep.equal({formula: 'SUM(($A$1:$A$3=$A2)*(B$1:B$3))', result: 1, shareType: 'array', ref: 'B2:B2'});
      expect(sheet.getCell('C3').value).to.deep.equal({formula: 'SUM(($A$1:$A$3=$A3)*(C$1:C$3))', result: 5, shareType: 'array', ref: 'C3:C3'});
      expect(sheet.getCell('D4').value).to.deep.equal({formula: 'SUM(($A$1:$A$3=$A4)*(D$1:D$3))', result: 9, shareType: 'array', ref: 'D4:D4'});
      expect(workbook.warnings).to.deep.equal([]);
      // nobody knows what it is if the array has more cells
      const other = await read([1, 1, 1, 2]);
      expect(other.worksheets[0].getCell('C3').value).to.equal(5);
      expect(other.warnings.map(({feature, count}) => [feature, count])).to.deep.equal([['formulas', 2]]);
    });

    // Excel 97 to 2003 takes the words over a column for its name, and Excel 2007 writes the cells
    it('has the cells in place of the words that are their name', async () => {
      const word = (kind, row, col, flags = 0x8000) => cat(u8(0x18, kind), u16(row, col | flags));
      const cells = cat(u8(0x25), u16(1, 4, 0xc001, 0xc001));
      const sum = cat(u8(0x19, 0x10), u16(0));
      // two cells have the words, and the last one is over the data
      const two = cat(u32(0x80000002), u16(0, 0, 1, 3));
      // only the first number says that they stay where they are
      const fixed = cat(u32(2), u16(0, 0xc000, 1, 0xc003));
      const formulas = {
        'SUM(B2:B5)': [cat(word(0x0a, 0, 1), cells, sum)],
        'SUM(B2:B5) ': [cat(word(0x0b, 9, 9), cells, sum), two],
        'B8*$C8': [cat(word(0x07, 0, 1), word(0x07, 0, 2, 0), u8(5))],
        'A3+A$4': [cat(word(0x06, 2, 1, 0xc000), word(0x06, 3, 1, 0), u8(3))],
        'D8': [word(0x0f, 9, 9), two],
        '$D8': [word(0x0f, 9, 9, 0), fixed],
        'B3': [cat(word(0x03, 0, 1), word(0x02, 2, 0), u8(0x0f))],
        'SUM($B$3)': [cat(word(0x02, 2, 0, 0), word(0x03, 0, 1, 0), u8(0x0f), sum)],
        'D3': [cat(word(0x0d, 9, 9), word(0x02, 2, 0), u8(0x0f)), two],
        'SUM(#REF!)': [cat(word(0x10, 0, 0), sum)],
        '#REF!': [word(0x01, 0, 0)],
      };
      for (const [text, [tokens, extra]] of Object.entries(formulas)) {
        const sheet = await sheetOf([X.formula(7, 0, tokens, {result: 1, extra})]); // eslint-disable-line no-await-in-loop
        expect(sheet.getCell('A8').formula, text).to.equal(text.trim());
        expect(sheet.workbook.warnings).to.deep.equal([]);
      }
      const unknown = {
        'a column that ends where nobody knows': [cat(word(0x03, 0, 1), sum)],
        'something around a column': [cat(word(0x03, 0, 1), u8(0x15), word(0x02, 2, 0), u8(0x0f))],
        'something around a row': [cat(word(0x03, 0, 1), word(0x02, 2, 0), u8(0x14, 0x0f))],
        'two columns': [cat(word(0x03, 0, 1), word(0x03, 0, 2), u8(0x0f))],
        'words that are not there': [word(0x0f, 0, 0)],
        'words that are cut': [word(0x0f, 0, 0), u32(0x3fffffff)],
        'no words': [word(0x0f, 0, 0), u32(0)],
        'another kind': [word(0x05, 0, 0)],
        // Excel does not open a file with =#REF!(1)
        'a function that is gone': [cat(word(0x10, 0, 0), u8(0x1e), u16(1), u8(0x22, 2), u16(255))],
      };
      for (const [what, [tokens, extra]] of Object.entries(unknown)) {
        const sheet = await sheetOf([X.formula(7, 0, tokens, {result: 1, extra})]); // eslint-disable-line no-await-in-loop
        expect(sheet.getCell('A8').value, what).to.equal(1);
        expect(sheet.workbook.warnings.map(({feature}) => feature)).to.deep.equal(['formulas']);
      }
    });

    it('knows that a word of a formula is not a name', async () => {
      const name = (text, tokens) => record(0x18, u16(0), u8(0, text.length), u16(tokens.length, 0, 0), u8(0, 0, 0, 0, 0), Buffer.from(text), tokens);
      const seven = cat(u8(0x1e), u16(7));
      const read = (...names) => load(X.file([X.formula(0, 0, cat(u8(0x43), u16(1, 0)))], {globals: [X.font('Arial'), X.xf(), ...names]}));
      const {worksheets, warnings, definedNames} = await read(name('age', u8()), name('Seven', seven), name('SEVEN', seven));
      expect(worksheets[0].getCell('A1').formula).to.equal('age');
      expect(definedNames.model.map(one => one.name)).to.deep.equal(['Seven']);
      expect(warnings).to.deep.equal([]);
      // two names that are not the same
      const other = await read(name('Seven', seven), name('SEVEN', cat(u8(0x1e), u16(8))));
      expect(other.warnings.map(({feature, count}) => [feature, count])).to.deep.equal([['definedNames', 1]]);
    });

    // calamine issue 847: a formula that is cut, or that says something wrong, ended the process
    const BROKEN = {
      'nothing at all': u8(),
      'a reference to a sheet that is not there': cat(u8(0x5a), u16(99, 0, 0)),
      'a reference that is cut': u8(0x44, 0),
      'a number that is cut': u8(0x1e),
      'a text that is cut': u8(0x17, 200, 0, 65),
      'a function that is not there': cat(u8(0x22, 1), u16(485)),
      'a function of the last number': cat(u8(0x22, 0), u16(0xffff)),
      'a command of a macro': cat(u8(0x22, 0), u16(0x80a3)),
      'more arguments than there are': cat(u8(0x22, 30), u16(4)),
      'an operator alone': u8(3),
      'the name number zero': cat(u8(0x43), u16(0, 0)),
      'a name that is not there': cat(u8(0x43), u16(9, 0)),
      'an array that is not there': cat(u8(0x60), Buffer.alloc(7)),
      'a jump that is too long': cat(u8(0x19, 4), u16(0xffff)),
      'an unknown token': u8(0x7f),
      'two values': cat(u8(0x1e), u16(1), u8(0x1e), u16(1)),
    };
    Object.keys(BROKEN).forEach(name => {
      it(`keeps the value if the formula has ${name}`, async () => {
        const workbook = await load(X.file([X.formula(0, 0, BROKEN[name], {result: 5}), X.number(1, 0, 6)]));
        expect(workbook.worksheets[0].getCell('A1').value).to.equal(5);
        expect(workbook.worksheets[0].getCell('A2').value).to.equal(6);
        expect(workbook.warnings).to.have.length(1);
        expect(workbook.warnings[0]).to.include({feature: 'formulas', worksheet: 'Sheet1', count: 1});
      });
    });

    it('give an error if a part of the formula is not there', async () => {
      const long = X.formula(0, 0, u8(0x1e, 1, 0), {result: 5});
      long.writeUInt16LE(500, 4 + 20);
      expect(await failure(X.file([long]))).to.match(/a cell is cut, in the cell A1/);
    });
  });

  describe('what is not read', () => {
    it('is in the warnings of the workbook', async () => {
      const records = [
        X.number(0, 0, 1),
        X.BOF(0x20),
        record(0x203, u16(9, 9, 0), f64(9)),
        X.EOF,
        record(0x1c, u16(0, 0, 0, 1)),
        record(0x1c, u16(1, 0, 0, 2)),
        record(0x1be, u32(3)),
      ];
      const sheets = [{name: 'Data', records}, {name: 'Chart', records: [], kind: 2, bof: 0x20}, {name: 'Module', records: [], kind: 6, bof: 6}];
      const workbook = await load(X.container({Workbook: X.stream({sheets}), _VBA_PROJECT_CUR: null}));
      expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(['Data']);
      expect(workbook.worksheets[0].getCell('J10').value).to.equal(null);
      expect(workbook.warnings.map(({feature, worksheet, count}) => `${worksheet || ''} ${feature} ${count}`).sort()).to.deep.equal([
        ' chartSheets 1',
        ' macroSheets 1',
        ' macros 1',
        'Data charts 1',
        'Data comments 2',
        'Data dataValidations 1',
      ]);
      workbook.warnings.forEach(({message}) => expect(message).to.be.a('string'));
    });

    it('the warnings are of the last file, and are not saved', async () => {
      const workbook = await load(X.file([record(0x1c, u16(0, 0, 0, 1))]));
      expect(workbook.warnings).to.have.length(1);
      expect(workbook.model).to.not.have.property('warnings');
      const next = new ExcelJS.Workbook();
      next.addWorksheet('x');
      await workbook.xlsx.load(await next.xlsx.writeBuffer());
      expect(workbook.warnings).to.deep.equal([]);
    });
  });

  describe('files that are broken or hostile', () => {
    const merge = (...list) => record(0xe5, u16(list.length, ...[].concat(...list)));

    it('merges that overlap do not end in an error', async () => {
      const workbook = await load(X.file([X.number(0, 0, 1), merge([0, 2, 0, 2], [1, 5, 1, 5], [4, 3, 0, 0], [7, 7, 0, 1])]));
      expect(workbook.worksheets[0].model.merges).to.deep.equal(['A1:C3', 'A8:B8']);
      expect(workbook.warnings[0]).to.include({feature: 'mergedCells', count: 2});
      // it knows them as the ones of any other sheet
      const [worksheet] = workbook.worksheets;
      expect(() => worksheet.mergeCells('C3:D4')).to.throw('already merged');
      worksheet.unMergeCells('B2');
      expect(worksheet.model.merges).to.deep.equal(['A8:B8']);
      worksheet.mergeCells('C3:D4');
      expect(worksheet.getCell('D4').master.address).to.equal('C3');
      await load(await workbook.xlsx.writeBuffer());
    });

    it('hidden names, and names of one sheet', async () => {
      const name = (flags, sheet, text, tokens) => record(0x18, u16(flags), u8(0, text.length), u16(tokens.length, 0, sheet), u8(0, 0, 0, 0), X.characters(text), tokens);
      const place = cat(u8(0x3a), u16(0, 0, 0));
      const after = [
        record(0x1ae, u16(1, 0x401)),
        record(0x17, u16(1, 0, 0, 0)),
        name(1, 0, 'secret', u8(0x1e, 5, 0)),
        name(3, 0, '_xlfn.IFERROR', u8(0x1c, 0x1d)),
        name(0, 1, 'here', place),
        name(0, 0, 'all', place),
      ];
      const workbook = await load(X.file([X.number(0, 0, 1)], {after}));
      const ranges = ['Sheet1!$A$1'];
      expect(workbook.model.definedNames).to.deep.equal([
        {name: 'secret', ranges: [], formula: '5', attributes: {hidden: '1'}},
        {name: 'here', ranges, localSheetId: 0},
        {name: 'all', ranges},
      ]);
      expect(workbook.warnings).to.deep.equal([]);
    });

    it('names that are a cell in an .xlsx, that has more columns, get a line before them as in Excel', async () => {
      const name = (flags, sheet, text, tokens) => record(0x18, u16(flags), u8(0, text.length), u16(tokens.length, 0, sheet), u8(0, 0, 0, 0), X.characters(text), tokens);
      const place = row => cat(u8(0x3a), u16(0, row, 0));
      const own = ['TAX2010', '_tax2010', 'Pod0001', 'R1C300', 'r70000c', 'xfd1048576', 'XFE1', 'A1048577', 'ABCD1', 'TAX', 'TAX2010x', 'Racer'];
      const after = [
        record(0x1ae, u16(1, 0x401)),
        record(0x17, u16(1, 0, 0, 0)),
        ...own.map((text, i) => name(0, 0, text, place(i))),
        // the same name in a sheet, one of VBA, and one that has nothing
        name(0, 1, 'tax2010', place(20)),
        name(0xe, 0, 'MAC1', u8()),
        name(0, 0, 'NOT1', u8()),
      ];
      const use = (row, number) => X.formula(row, 0, cat(u8(0x43), u16(number, 0)));
      // a link to a name
      const link = (col, to) => record(0x1b8, u16(0, 0, col, col), Buffer.alloc(16), u32(2, 8, to.length + 1), Buffer.from(`${to}\0`, 'utf16le'));
      const links = [link(3, 'tax2010'), link(4, 'Sheet1!TAX2010'), link(5, 'TAX2010!A1')];
      const records = [use(0, 1), use(1, 2), use(2, own.length + 1), use(3, own.length + 3), ...[3, 4, 5].map(col => X.number(0, col, 1)), ...links];
      const workbook = await load(X.file(records, {after}));
      const news = ['__TAX2010', '_tax2010', '_Pod0001', '_R1C300', '_r70000c', '_xfd1048576', ...own.slice(6), '__TAX2010'];
      expect(workbook.model.definedNames.map(({name: text}) => text)).to.deep.equal(news);
      const [sheet] = workbook.worksheets;
      expect([1, 2, 3, 4].map(row => sheet.getCell(row, 1).formula)).to.deep.equal(['__TAX2010', '_tax2010', '__TAX2010', '_NOT1']);
      expect(['D1', 'E1', 'F1'].map(cell => sheet.getCell(cell).hyperlink)).to.deep.equal(['#__TAX2010', '#Sheet1!__TAX2010', '#TAX2010!A1']);
    });

    describe('what Excel takes in an .xls, and repairs in an .xlsx', () => {
      const own = [record(0x1ae, u16(1, 0x401)), record(0x17, u16(1, 0, 0, 0))];
      const name = (text, tokens) => record(0x18, u16(0), u8(0, text.length), u16(tokens.length, 0, 0), u8(0, 0, 0, 0), X.characters(text), tokens);
      const place = row => cat(u8(0x3a), u16(0, row, 0));
      const link = (col, to) => record(0x1b8, u16(0, 0, col, col), Buffer.alloc(16), u32(2, 8, to.length + 1), Buffer.from(`${to}\0`, 'utf16le'));

      it('names with a space or another sign, and those that start with a number', async () => {
        const olds = ['my tax', 'my_tax', 'a-b', '1st', '.x', 'Preço?', 'a.b\\c'];
        const after = [...own, ...olds.map((text, i) => name(text, place(i)))];
        const use = X.formula(0, 0, cat(u8(0x43), u16(1, 0)));
        const workbook = await load(X.file([use, X.number(0, 3, 1), link(3, 'my tax')], {after}));
        const news = ['_my_tax', 'my_tax', 'a_b', '_1st', '_.x', 'Preço?', 'a.b\\c'];
        expect(workbook.model.definedNames.map(one => one.name)).to.deep.equal(news);
        const [sheet] = workbook.worksheets;
        expect(sheet.getCell('A1').formula).to.equal('_my_tax');
        expect(sheet.getCell('D1').hyperlink).to.equal('#_my_tax');
      });

      it('names with a sign that Excel does not take in an .xlsx, or not at the start', async () => {
        const olds = ['a»b', 'Marca®', '100€', '÷a', 'a°½', '٣a', 'a٣', 'ação', '하나', 'a←b', '😀', '\uf8f7a', 'a\uf8f7', 'c\u2060d', '\ue000a'];
        const workbook = await load(X.file([X.number(0, 0, 1)], {after: [...own, ...olds.map((text, i) => name(text, place(i)))]}));
        const news = ['a_b', 'Marca_', '_100€', '÷a', 'a°½', '_٣a', 'a٣', 'ação', '하나', 'a←b', '😀', '_\uf8f7a', 'a\uf8f7', 'c_d', '\ue000a'];
        expect(workbook.model.definedNames.map(one => one.name)).to.deep.equal(news);
      });

      it('names that start as the place of a cell, like R2D2', async () => {
        const olds = ['R2D2', 'c3_x', 'RC5.y', 'r', 'C', 'rc', 'R_1', 'Cost', 'RCx', 'AB3x'];
        const workbook = await load(X.file([X.number(0, 0, 1)], {after: [...own, ...olds.map((text, i) => name(text, place(i)))]}));
        const news = [...olds.slice(0, 6).map(text => `_${text}`), ...olds.slice(6)];
        expect(workbook.model.definedNames.map(one => one.name)).to.deep.equal(news);
      });

      it('a macro with the name of a function of Excel', async () => {
        const macro = (text, flags = 0xe) => record(0x18, u16(flags), u8(0, text.length), u16(0, 0, 0), u8(0, 0, 0, 0), X.characters(text));
        const call = (row, number) => X.formula(row, 0, cat(u8(0x23), u16(number, 0), u8(0x1e, 5, 0), u8(0x42, 2), u16(255)));
        const workbook = await load(X.file([1, 2, 3, 4].map(number => call(number - 1, number)), {after: [...own, macro('Sum'), macro('Mine'), macro('_xlfn.IFERROR', 3), macro('ISEVEN')]}));
        const [sheet] = workbook.worksheets;
        // ISEVEN was in an add-in
        expect([1, 2, 3, 4].map(row => sheet.getCell(row, 1).formula)).to.deep.equal(['_xludf.Sum(5)', 'Mine(5)', 'IFERROR(5)', 'ISEVEN(5)']);
      });

      it('a name for a cell of the sheet that is open', async () => {
        const after = [...own, name('here', u8(0x24, 0, 0, 0, 0)), name('area', u8(0x25, 0, 0, 1, 0, 0, 0, 1, 0))];
        const workbook = await load(X.file([X.number(0, 0, 1)], {after}));
        expect(workbook.model.definedNames.map(({formula}) => formula)).to.deep.equal(['!$A$1', '!$A$1:$B$2']);
      });

      it('a formula with a name of another sheet, or with a name that a sheet has too', async () => {
        const of = (sheet, text, row) =>
          record(0x18, u16(0), u8(0, text.length), u16(7, 0, sheet), u8(0, 0, 0, 0), X.characters(text), place(row));
        const after = [
          record(0x1ae, u16(2, 0x401)),
          record(0x17, u16(3, 0, 0, 0, 0, 1, 1, 0, 0xfffe, 0xfffe)),
          of(2, 'Rate', 0),
          of(0, 'rate', 1),
          of(0, 'All', 2),
        ];
        const use = (row, ref, number) => X.formula(row, 0, cat(u8(0x39), u16(ref), u32(number)));
        const records = [use(0, 1, 1), use(1, 2, 2), use(2, 2, 3)];
        const sheets = [{name: 'One', records}, {name: 'My taxes', records: []}];
        const workbook = await load(X.container({Workbook: X.stream({sheets, after})}));
        const formulas = [1, 2, 3].map(row => workbook.worksheets[0].getCell(row, 1).formula);
        expect(formulas).to.deep.equal(['\'My taxes\'!Rate', '[0]!rate', 'All']);
      });

      it('a number of many digits in a formula, which Excel would cut', async () => {
        const numbers = [0.9642379999999999, 1 / 3, 0.1, 1e21, 123456789012345680, Number.MIN_VALUE];
        const workbook = await load(X.file(numbers.map((number, i) => X.formula(i, 0, cat(u8(0x1f), f64(number))))));
        const formulas = numbers.map((_, i) => workbook.worksheets[0].getCell(i + 1, 1).formula);
        expect(formulas).to.deep.equal(['0.964238', '0.333333333333333', '0.1', '1E+21', '123456789012346000', '5E-324']);
      });

      it('GETPIVOTDATA has its last result, because its pivot table is not read', async () => {
        const call = X.formula(0, 0, cat(u8(0x1e, 5, 0), u8(0x1e, 5, 0), u8(0x42, 2), u16(358)));
        const workbook = await load(X.file([call]));
        expect(workbook.worksheets[0].getCell('A1').value).to.be.a('number');
        expect(workbook.warnings.map(({feature, count}) => [feature, count])).to.deep.equal([['pivotFormulas', 1]]);
      });

      it('the functions of the old add-in for analysis', async () => {
        const known = text => record(0x23, u16(0, 0, 0), u8(text.length), X.characters(text), u16(0));
        const after = [
          record(0x1ae, u16(0), X.text16('\x01\x05Analysis\x03ATPVBAEN.XLA')),
          known('WEEKNUM'),
          record(0x1ae, u16(0), X.text16('\x01\x05Mine\x03TAXES.XLA')),
          known('TAXOF'),
          record(0x17, u16(2, 0, 0xfffe, 0xfffe, 1, 0xfffe, 0xfffe)),
        ];
        const call = (row, ref) =>
          X.formula(row, 0, cat(u8(0x39), u16(ref), u32(1), u8(0x1e, 5, 0), u8(0x42, 2), u16(255)));
        const workbook = await load(X.file([call(0, 0), call(1, 1)], {after}));
        const [sheet] = workbook.worksheets;
        expect([1, 2].map(row => sheet.getCell(row, 1).formula)).to.deep.equal(['WEEKNUM(5)', '[2]!TAXOF(5)']);
        const told = workbook.warnings.map(({feature, count}) => [feature, count]);
        expect(told).to.deep.equal([]);
      });

      it('sheets with a name that is too long, or with a sign that it cannot have', async () => {
        const long = '301. exposures by cpty and agreement';
        const olds = [`${long}_1`, `${long}_2`, 'a/b[c]', 'a_b_c_', '\'x\'', 'Good'];
        const uses = olds.map((_, i) => X.formula(i, 0, cat(u8(0x3a), u16(i, 0, 1))));
        const links = [link(3, `'${olds[1]}'!A1`), link(4, '\'\'\'x\'\'\'!A1'), link(5, 'Good!A1')];
        const cells = [3, 4, 5].map(col => X.number(0, col, 1));
        const sheets = olds.map((text, i) => ({name: text, records: i ? [] : [uses[0], ...cells, ...uses.slice(1), ...links]}));
        const after = [record(0x1ae, u16(olds.length, 0x401)), record(0x17, u16(olds.length, ...olds.flatMap((_, i) => [0, i, i])))];
        const file = X.container({Workbook: X.stream({sheets, after})});
        const workbook = await load(file);
        const news = ['301. exposures by cpty and agre', '301. exposures by cpty and ag~2', 'a_b_c_~2', 'a_b_c_', 'x', 'Good'];
        expect(workbook.worksheets.map(sheet => sheet.name)).to.deep.equal(news);
        const [sheet] = workbook.worksheets;
        expect(olds.map((_, i) => sheet.getCell(i + 1, 1).formula)).to.deep.equal([
          `'${news[0]}'!$B$1`, `'${news[1]}'!$B$1`, '\'a_b_c_~2\'!$B$1', 'a_b_c_!$B$1', 'x!$B$1', 'Good!$B$1',
        ]);
        expect(['D1', 'E1', 'F1'].map(cell => sheet.getCell(cell).hyperlink)).to.deep.equal([`#'${news[1]}'!A1`, '#x!A1', '#Good!A1']);
        const told = workbook.warnings.map(({feature, worksheet, count}) => [feature, worksheet, count]);
        expect(told).to.deep.equal([0, 1, 2, 4].map(i => ['renamedSheets', news[i], 1]));
        expect(workbook.warnings[1].message).to.include(`"${olds[1]}"`);
        await load(await workbook.xlsx.writeBuffer());
      });

      it('columns that go up to IV, the last one, go up to the last one of an .xlsx', async () => {
        const column = (first, last, flags = 0) => record(0x7d, u16(first, last, 2560, 15, flags, 0));
        const colsOf = async (records, change = () => {}) => {
          const workbook = await load(X.file([X.number(0, 0, 1), ...records]));
          const [sheet] = workbook.worksheets;
          change(sheet);
          expect(sheet.columns.length).to.be.at.most(300);
          const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
          const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
          return [...xml.matchAll(/<col min="(\d+)" max="(\d+)"[^>]*?( hidden="1")?[^>]*>/g)].map(([, min, max]) => `${min}-${max}`);
        };
        expect(await colsOf([column(0, 1), column(6, 255, 1)])).to.deep.equal(['1-2', '7-16384']);
        expect(await colsOf([column(0, 254)])).to.deep.equal(['1-255']);
        expect(await colsOf([column(6, 256, 1)])).to.deep.equal(['7-16384']);
        // also after a change
        expect(await colsOf([column(6, 255, 1)], sheet => sheet.spliceColumns(1, 0, []))).to.deep.equal(['8-16384']);
        expect(await colsOf([column(6, 255, 1)], sheet => { sheet.getColumn(300).width = 5; })).to.deep.equal(['7-256', '300-300']);
      });

      it('a text that is longer than a cell can have stays whole, with a warning', async () => {
        for (const [size, warnings] of [[32767, []], [32768, [['longTexts', 1]]]]) {
          const parts = [];
          for (let left = size; left > 0; left -= 8000) parts.push(Buffer.alloc(Math.min(left, 8000), 'x'));
          const [first, ...rest] = parts;
          const texts = [record(0xfc, u32(1, 1), u16(size), u8(0), first), ...rest.map(part => record(0x3c, u8(0), part))];
          const workbook = await load(X.file([X.shared(0, 0, 0)], {after: texts}));
          expect(workbook.worksheets[0].getCell('A1').value).to.have.length(size);
          expect(workbook.warnings.map(({feature, count}) => [feature, count])).to.deep.equal(warnings);
        }
      });
    });

    describe('a new name that something still calls by the old one', () => {
      const name = (text, tokens) => record(0x18, u16(0), u8(0, text.length), u16(tokens.length, 0, 0), u8(0, 0, 0, 0), X.characters(text), tokens);
      const place = cat(u8(0x3a), u16(0, 0, 0));
      const text = value => cat(u8(0x17), X.text8(value));
      const A2 = cat(u8(0x44), u16(1, 0));
      const indirect = tokens => cat(tokens, u8(0x42, 1), u16(148));
      const TEXT = u8(0, 0, 0, 0, 0, 0, 255, 255);
      const calls = async (records, names = []) => {
        const after = [record(0x1ae, u16(1, 0x401)), record(0x17, u16(1, 0, 0, 0)), name('TAX2010', place), name('QTR1', place), name('Total', place), ...names];
        const workbook = await load(X.file(records, {after}));
        expect(workbook.model.definedNames.slice(0, 3).map(one => one.name)).to.deep.equal(['_TAX2010', '_QTR1', 'Total']);
        return workbook.warnings.map(({feature, count}) => [feature, count]);
      };

      it('has a warning', async () => {
        const one = [['renamedNames', 1]];
        // INDIRECT("tax2010"), and with the sheet
        expect(await calls([X.formula(0, 0, indirect(text('tax2010')))])).to.deep.equal(one);
        expect(await calls([X.formula(0, 0, indirect(text('Sheet1!TAX2010')))])).to.deep.equal(one);
        expect(await calls([X.formula(0, 0, indirect(text('TAX2010'))), X.formula(1, 0, indirect(text('QTR1')))])).to.deep.equal([['renamedNames', 2]]);
        // INDIRECT(A2), where A2 has the text, or a formula with it
        expect(await calls([X.formula(0, 0, indirect(A2)), X.label(1, 0, 'TAX2010')])).to.deep.equal(one);
        const result = record(0x207, X.text16('TAX2010'));
        expect(await calls([X.formula(0, 0, indirect(A2)), X.formula(1, 0, u8(0x1e, 1, 0), {result: TEXT}), result])).to.deep.equal(one);
        // in another name, and in the list of a cell
        expect(await calls([X.number(0, 0, 1)], [name('other', indirect(text('TAX2010')))])).to.deep.equal(one);
        const none = cat(u16(1), u8(0, 0));
        const formula = indirect(text('QTR1'));
        const list = record(0x1be, u32(3), none, none, none, none, u16(formula.length, 0), formula, u16(0, 0), u16(1, 0, 0, 0, 0));
        expect(await calls([X.number(0, 0, 1), list])).to.deep.equal(one);
      });

      it('has none if nothing calls it', async () => {
        const plain = [X.label(1, 0, 'TAX2010'), X.formula(2, 0, text('TAX2010'))];
        expect(await calls(plain)).to.deep.equal([]);
        expect(await calls([X.formula(0, 0, indirect(text('Total'))), X.label(1, 0, 'TAX2010 is new')])).to.deep.equal([]);
      });

      it('takes no time to find', async () => {
        const quotes = X.formula(0, 0, indirect(text('"'.repeat(250))));
        const records = Array.from({length: 40000}, (_, i) => (i % 2 ? X.label(i, 0, `TAX${i}`) : cat(quotes.subarray(0, 4), u16(i), quotes.subarray(6))));
        const start = Date.now();
        await calls(records);
        expect(Date.now() - start).to.be.below(5000);
      });
    });

    it('no name of a sheet that is not read, for Excel repairs a file that has one', async () => {
      const place = ref => cat(u8(0x3a), u16(ref, 0, 0));
      const name = (text, tokens) => record(0x18, u16(0), u8(0, text.length), u16(tokens.length, 0, 0), u8(0, 0, 0, 0), X.characters(text), tokens);
      const after = [
        record(0x1ae, u16(2, 0x401)),
        // the sheets of each reference: Data, Macro, from Data to Macro
        record(0x17, u16(3, 0, 0, 0, 0, 1, 1, 0, 0, 1)),
        name('good', place(0)),
        name('macro', place(1)),
        name('both', place(2)),
        // Data!$A$1+Macro!$A$1
        name('sum', cat(place(0), place(1), u8(3))),
        name('text', cat(u8(0x17), X.text8('Macro!A1'))),
      ];
      const sheets = [{name: 'Data', records: [X.number(0, 0, 1)]}, {name: 'Macro', records: [], kind: 6, bof: 6}];
      const workbook = await load(X.container({Workbook: X.stream({sheets, after})}));
      expect(workbook.model.definedNames).to.deep.equal([
        {name: 'good', ranges: ['Data!$A$1']},
        {name: 'text', ranges: [], formula: '"Macro!A1"'},
      ]);
      expect(workbook.warnings.map(({feature, count}) => [feature, count])).to.deep.equal([['macroSheets', 1], ['definedNames', 3]]);
    });

    it('merges with a wrong count, or without one', async () => {
      const wrong = await sheetOf([record(0xe5, u16(9000, 0, 1, 0, 1)), record(0xe5)]);
      expect(wrong.model.merges).to.deep.equal(['A1:B2']);
    });

    const ERRORS = {
      'a list of texts that is cut': () => X.file([], {after: [record(0xfc, u32(1, 1), u16(5), u8(8))]}),
      'a list of texts with an empty record after it': () => X.file([], {after: [record(0xfc, u32(1, 1), u16(5), u8(0), u8(65)), record(0x3c)]}),
      'a text that is not in the list': () => X.file([X.shared(0, 0, 7)]),
      'a cell that is cut': () => X.file([record(0x203, u16(0, 0, 0))]),
      'numbers side by side with the wrong last column': () => X.file([record(0xbd, u16(0, 5, 0), u32(6), u16(2))]),
      'empty cells side by side with the wrong last column': () => X.file([record(0xbe, u16(0, 0, 0, 0, 9))]),
      'a sheet that is not in the file': () => X.container({Workbook: X.stream({sheets: [{name: 'a', records: []}, {name: 'b', records: [], at: 3}]}).subarray(0, -24)}),
      'no end': () => X.file([X.number(0, 0, 1)]).subarray(0, 600),
      'only the start of the container': () => fs.readFileSync(FILE).subarray(0, 300),
      'half of the bytes': () => fs.readFileSync(FILE).subarray(0, 7000),
      'no sheet': () => X.container({Workbook: X.stream({sheets: []})}),
    };
    Object.keys(ERRORS).forEach(name => {
      it(`gives an error for ${name}`, async () => {
        const message = await failure(ERRORS[name]());
        expect(message).to.match(/^The \.xls file (is damaged or incomplete: |has no sheet)/);
        expect(message).to.not.match(/panic/);
      });
    });

    it('does not read the same sheet thousands of times', async () => {
      const records = Array.from({length: 2000}, (_, i) => X.number(i, 0, i));
      const sheets = Array.from({length: 500}, (_, i) => ({name: `s${i}`, records: i ? [] : records}));
      const stream = X.stream({sheets});
      const first = stream.indexOf(X.BOF(0x10));
      for (let at = stream.indexOf(record(0x85).subarray(0, 2)); stream.readUInt16LE(at) === 0x85; at += 4 + stream.readUInt16LE(at + 2)) {
        stream.writeUInt32LE(first, at + 4);
      }
      const workbook = await load(X.container({Workbook: stream}));
      expect(workbook.worksheets.map(({rowCount}) => rowCount)).to.deep.equal(sheets.map((_, i) => (i ? 0 : 2000)));
      // without the last one, nobody knows which place is that of another sheet
      const less = stream.subarray(0, -X.BOF(0x10).length - X.EOF.length);
      expect(await failure(X.container({Workbook: less}))).to.match(/two sheets are in the same place/);
    });

    it('500 files broken at random give a workbook or a clear error', async function() {
      this.timeout(30000);
      const {workbooks, errors, bad} = await fuzz(1, 500);
      expect(bad).to.deep.equal([]);
      expect(workbooks).to.be.above(100);
      expect(errors).to.be.above(100);
    });

    it('500 files with much around the cells, broken at random, give a workbook or a clear error', async function() {
      this.timeout(30000);
      const {workbooks, errors, bad} = await fuzz(1, 500, [], true);
      expect(bad).to.deep.equal([]);
      expect(workbooks).to.be.above(100);
      expect(errors).to.be.above(50);
    });

    // a sheet name that is not possible, and a view that starts out of the sheet
    [106972, 112615, 114416].forEach(seed => {
      it(`the file of seed ${seed}`, async () => {
        expect((await fuzz(seed, 1)).bad).to.deep.equal([]);
      });
    });

    it('stops at OXCEL_MAX_UNPACKED_MB', async () => {
      // each empty cell has two bytes here, and much more in memory
      const styles = Buffer.alloc(512);
      const rows = Array.from({length: 8000}, (_, i) => record(0xbe, u16(i, 0), styles, u16(255)));
      const bytes = X.file(rows);
      const before = process.env.OXCEL_MAX_UNPACKED_MB;
      try {
        process.env.OXCEL_MAX_UNPACKED_MB = '20';
        expect(await failure(bytes)).to.match(/The file needs \d+ MB more when unpacked, and the limit is 20 MB/);
        process.env.OXCEL_MAX_UNPACKED_MB = '200';
        expect(await failure(bytes)).to.equal('no error');
        // one merge of the whole sheet is an object for each cell
        process.env.OXCEL_MAX_UNPACKED_MB = '100';
        expect(await failure(X.file([merge([0, 65535, 0, 255])]))).to.match(/the limit is 100 MB/);
      } finally {
        if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
        else process.env.OXCEL_MAX_UNPACKED_MB = before;
      }
    });
  });

  // what was wrong in calamine once. The others of its list have a test above
  describe('closed issues of calamine', () => {
    const own = [record(0x1ae, u16(3, 0x401)), record(0x17, u16(3, 0, 2, 2, 0, 0, 0, 0, 1, 1))];
    const old = (records, more = []) =>
      X.container({
        Book: X.stream({
          version: 0x500,
          globals: [
            record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, 5), Buffer.from('Arial')),
            ...more,
            record(0xe0, u16(0, 0, 1, 0x20), u32(0, 0)),
            record(0xe0, u16(0, 164, 1, 0x20), u32(0, 0)),
          ],
          sheets: [{name: 'Old', records}],
        }),
      });

    it('150, 195, 806: the size that a sheet declares means nothing', async () => {
      const sheet = await sheetOf([record(0x200, u32(0, 0xffffffff), u16(0, 0xffff, 0)), record(0x200, u8(1)), X.number(1, 1, 5)]);
      expect(sheet.dimensions.range).to.equal('B2:B2');
    });

    it('193: a code page that nobody knows', async () => {
      const workbook = await load(X.file([X.label(0, 0, 'é')], {globals: [record(0x42, u16(5212)), X.font('Arial'), X.xf()]}));
      expect(workbook.worksheets[0].getCell('A1').value).to.equal('é');
    });

    it('262, 719: the sheets are in the order of their list, and a formula names the right one', async () => {
      const formula = X.formula(0, 0, cat(u8(0x5a), u16(0, 0, 0xc000), u8(0x5a), u16(1, 0, 0xc000), u8(3), u8(0x5a), u16(2, 0, 0xc000), u8(3)));
      const sheets = ['first', 'second', 'third'].map(name => ({name, records: [formula]}));
      const workbook = await load(X.container({Workbook: X.stream({sheets, after: own})}));
      expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(['first', 'second', 'third']);
      expect(workbook.worksheets[1].getCell('A1').formula).to.equal('third!A1+first!A1+second!A1');
    });

    it('279: a text with fonts and other data does not move the next ones', async () => {
      const first = cat(u16(4), u8(0x0c), u16(1), u32(6), Buffer.from('abcd'), u16(2, 0), Buffer.from('extra!'));
      const sheet = await sheetOf([X.shared(0, 0, 0), X.shared(0, 1, 1)], {after: [record(0xfc, u32(2, 2), first, X.text16('next'))]});
      expect(sheet.getCell('A1').value.richText.map(({text}) => text)).to.deep.equal(['ab', 'cd']);
      expect(sheet.getCell('B1').value).to.equal('next');
    });

    it('343: an error that nobody knows', async () => {
      const sheet = await sheetOf([record(0x205, u16(0, 0, 0), u8(3, 1))]);
      expect(sheet.getCell('A1').value).to.deep.equal({error: '#VALUE!'});
    });

    it('374, 655: the texts with fonts in the cell, also of Excel 5.0', async () => {
      const text = 'a long text '.repeat(30);
      const workbook = await load(old([record(0xd6, u16(0, 0, 0, text.length), Buffer.from(text), u8(1, 7, 0))]));
      expect(workbook.worksheets[0].getCell('A1').value.richText.map(part => part.text).join('')).to.equal(text);
      const sheet = await sheetOf([record(0xd6, u16(0, 0, 0), X.text16('rich'), u16(1, 2, 0))]);
      expect(sheet.getCell('A1').value.richText.map(part => part.text)).to.deep.equal(['ri', 'ch']);
    });

    it('678: a text without characters is a text', async () => {
      const sheet = await sheetOf([X.label(0, 0, ''), X.shared(0, 1, 0)], {after: [record(0xfc, u32(1, 1), X.text16(''))]});
      expect(sheet.getCell('A1').value).to.equal('');
      expect(sheet.getCell('B1').value).to.equal('');
    });

    it('731: a text of a formula with two bytes for each character', async () => {
      const sheet = await sheetOf([X.formula(0, 0, cat(u8(0x17), X.text8('日本 "x"')))]);
      expect(sheet.getCell('A1').formula).to.equal(['"日本 ', 'x', '"'].join('""'));
    });

    it('a formula with the number that its record had before Excel 5.0', async () => {
      for (const kind of [0x206, 0x406]) {
        const cell = X.formula(0, 1, u8(0x1e, 3, 0), {result: 3});
        cell.writeUInt16LE(kind, 0);
        const sheet = await sheetOf([X.number(0, 0, 1), cell, X.number(0, 2, 2)]);
        expect(sheet.getRow(1).values.slice(1)).to.deep.equal([1, {formula: '3', result: 3}, 2]);
        expect(sheet.workbook.warnings).to.deep.equal([]);
      }
    });

    it('798: a format of the file counts more than the one Excel has with that number', async () => {
      const globals = [X.font('Arial'), X.format(55, '0.00'), X.xf({format: 55}), X.xf({format: 57})];
      const sheet = await sheetOf([X.number(0, 0, 40000), X.number(0, 1, 40000, 1)], {globals});
      expect(sheet.getCell('A1').value).to.equal(40000);
      expect(sheet.getCell('B1').value).to.be.an.instanceof(Date);
    });

    it('612, 814: names with the constant of an array, and of a sheet that is not there', async () => {
      const name = (text, tokens, extra) => record(0x18, u16(0), u8(0, text.length), u16(tokens.length, 0, 0), u8(0, 0, 0, 0), X.characters(text), tokens, extra);
      const after = [
        ...own,
        name('list', cat(u8(0x60), Buffer.alloc(7)), cat(u8(1), u16(0), u8(1), X.f64(1), u8(1), X.f64(2))),
        name('far', cat(u8(0x3a), u16(0, 0, 0)), Buffer.alloc(0)),
      ];
      const workbook = await load(X.file([X.number(0, 0, 1)], {after}));
      expect(workbook.model.definedNames).to.deep.equal([
        {name: 'list', ranges: [], formula: '{1,2}'},
        {name: 'far', ranges: [], formula: '#REF!'},
      ]);
      expect(workbook.warnings).to.deep.equal([]);
    });

    it('870: the number formats of Excel 5.0', async () => {
      const format = record(0x41e, u16(164), u8(8), Buffer.from('#,##0.00'));
      const workbook = await load(old([X.number(0, 0, 40000, 1)], [format]));
      expect(workbook.worksheets[0].getCell('A1').value).to.equal(40000);
      expect(workbook.worksheets[0].getCell('A1').numFmt).to.equal('#,##0.00');
    });

    it('880: each cell has its number format, also side by side and without a value', async () => {
      const globals = [X.font('Arial'), X.format(164, '"$"#,##0.00'), X.xf(), X.xf({format: 164})];
      const records = [record(0xbd, u16(0, 0, 0), u32(6), u16(1), u32(6), u16(1)), record(0xbe, u16(1, 0, 1, 0, 1)), record(0x201, u16(2, 0, 1))];
      const sheet = await sheetOf(records, {globals});
      expect(['A1', 'B1', 'A2', 'B2', 'A3'].map(address => sheet.getCell(address).numFmt)).to.deep.equal([undefined, '"$"#,##0.00', '"$"#,##0.00', undefined, '"$"#,##0.00']);
    });
  });

  it('writes an .xlsx, and never an .xls', async () => {
    const workbook = await load(fs.readFileSync(FILE));
    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    expect(Object.keys(zip.files)).to.include('xl/worksheets/sheet3.xml');
  });
});
