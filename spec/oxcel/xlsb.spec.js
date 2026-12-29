// The binary workbooks, .xlsb. Excel for Mac opens the file of ./xlsb-file.js without a repair, and says the same of its
// rules, validations and formulas
const fs = require('fs');
const os = require('os');
const path = require('path');
const {expect} = require('chai');
const {load, texts, stream} = require('./files');
const B = require('./xlsb-file');

const ExcelJS = verquire('exceljs');
const {record, row, cell, u8, u16, u32, i32, f64, str, xlsbFile} = B;

const read = name => fs.readFileSync(path.join(__dirname, 'data/xlsb', name));
const SHEET = 'xl/worksheets/sheet1.bin';
const errorOf = promise => promise.then(() => undefined, error => error);
const typeOf = bytes => (bytes[0] & 128 ? (bytes[0] & 127) | ((bytes[1] & 127) << 7) : bytes[0]);
// the file with other cells in its second sheet
const withCells = (...cells) =>
  xlsbFile(parts => {
    parts['xl/worksheets/sheet2.bin'] = [record(129), record(145), ...cells, record(146), record(130)];
  });
const featuresOf = ({warnings}) => warnings.map(({feature, worksheet, count}) => [feature, worksheet, count]);

describe('oxcel: an .xlsb', () => {
  describe('with something of each kind', () => {
    // as it is, and after a save as an .xlsx
    const both = {};
    before(async () => {
      both.now = await load(xlsbFile());
      both.saved = await load(await both.now.xlsx.writeBuffer());
    });
    const each = (name, check) =>
      it(name, () => {
        Object.values(both).forEach(workbook => check(workbook.worksheets[0], workbook));
      });

    each('gives no warning', (sheet, workbook) => {
      expect(workbook.warnings).to.deep.equal([]);
      expect(workbook.worksheets.map(({name, state}) => [name, state])).to.deep.equal([
        ['Data', 'visible'],
        ["It's 2", 'visible'],
        ['Hidden', 'hidden'],
      ]);
    });

    each('has the values of the cells', sheet => {
      const values = {};
      sheet.eachRow(one =>
        one.eachCell(({address, value}) => {
          if (value !== null) values[address] = value;
        })
      );
      const {C1, ...others} = values;
      expect(C1.richText.map(({text}) => text)).to.deep.equal(['ab ', 'cd']);
      expect(C1.richText[1].font).to.include({bold: true, italic: true, size: 14, name: 'Arial'});
      expect(others).to.deep.equal({
        A1: 'Name',
        B1: 'Sum',
        D1: 'a_x0041_\u0001',
        A2: {text: ' two  spaces ', hyperlink: "#'It''s 2'!A1", tooltip: 'Go'},
        B2: 12345,
        C2: 123.45,
        D2: 1.5,
        A3: {text: new Date('2025-12-09T06:00:00Z'), hyperlink: 'https://example.com/'},
        B3: true,
        C3: {error: '#DIV/0!'},
        A4: {formula: 'B2*2', result: 24690, ref: 'A4:A6', shareType: 'shared'},
        A5: {sharedFormula: 'A4', result: 2},
        B5: {formula: '"x\ny"', result: 'x\ny'},
        A6: {sharedFormula: 'A4', result: 0},
        B6: {formula: 'B2>5', result: true},
        C6: {formula: '#N/A', result: {error: '#N/A'}},
        A7: {formula: '$A$1:$B$1', result: 5, ref: 'A7:B7', shareType: 'array'},
        B7: 6,
        B8: {ref: 'B8:B9', shareType: 'dataTable', result: 7, dataTable: {dt2D: '0', dtr: '0', r1: 'B2'}},
        B9: 8,
        A11: 'Kind',
        B11: 'How many',
        A12: 'a',
        B12: {formula: '3*4', result: 12},
        A13: 'b',
        B13: {formula: '3*4', result: 12},
        A14: 'All',
        B14: {formula: 'SUBTOTAL(109,Items[How many])', result: 24},
      });
      expect(sheet.getCell('A6').formula).to.equal('B4*2');
    });

    each('has the styles, rows and columns', sheet => {
      const {font, fill, numFmt} = sheet.getCell('A1');
      expect(font).to.include({name: 'Arial', bold: true, italic: true, size: 14});
      expect(fill).to.deep.include({pattern: 'solid', fgColor: {argb: 'FFFFCC00'}});
      expect(numFmt).to.equal('0.0" kg"');
      expect(sheet.getCell('A3').numFmt).to.equal('mm-dd-yy');
      expect([1, 2, 3, 6].map(n => sheet.getRow(n)).map(({height, hidden, outlineLevel, collapsed}) => [height, hidden, outlineLevel, collapsed])).to.deep.equal([
        [24, false, 0, false],
        [undefined, false, 0, false],
        // it is so for each row of the last level
        [undefined, true, 1, true],
        [undefined, false, 0, false],
      ]);
      expect([1, 2, 3, 4, 5].map(n => sheet.getColumn(n)).map(({width, hidden}) => [width, hidden])).to.deep.equal([
        [20, false],
        [undefined, false],
        [12.5, true],
        [12.5, true],
        [undefined, false],
      ]);
      expect(sheet.model.merges).to.deep.equal(['A10:C10']);
      expect(sheet.autoFilter).to.equal('A1:D10');
    });

    each('has the view, the page and the protection', sheet => {
      expect(sheet.views[0]).to.deep.include({state: 'frozen', xSplit: 1, ySplit: 1, topLeftCell: 'B2', zoomScale: 120});
      expect(sheet.properties.tabColor).to.deep.equal({argb: 'FF00B050'});
      expect(sheet.pageSetup).to.deep.include({
        margins: {left: 0.5, right: 0.5, top: 1, bottom: 1, header: 0.3, footer: 0.3},
        paperSize: 9,
        orientation: 'landscape',
        scale: 80,
        firstPageNumber: 3,
        horizontalCentered: true,
        verticalCentered: true,
      });
      expect(sheet.headerFooter).to.deep.include({differentOddEven: true, oddHeader: '&LLeft', oddFooter: '&P', evenHeader: '&REven'});
      expect(sheet.sheetProtection).to.include({sheet: true, password: 'CC1A', formatColumns: true});
    });

    each('has the conditional formats', sheet => {
      const rules = {};
      sheet.conditionalFormattings.forEach(({ref, rules: list}) => {
        rules[ref] = list;
      });
      expect(Object.keys(rules)).to.have.members(['B2:B9', 'C2:C9', 'D2:D9', 'E2:E9', 'F2:F9', 'I2:I9']);
      const [more, text, other] = rules['B2:B9'];
      expect(more).to.deep.include({type: 'cellIs', operator: 'greaterThan', stopIfTrue: true, formulae: ['100']});
      expect(more.style.fill.bgColor).to.deep.equal({argb: 'FFFF0000'});
      expect(text).to.deep.include({type: 'containsText', operator: 'containsText', text: 'ab'});
      expect(other).to.deep.include({type: 'cellIs', operator: 'greaterThan', formulae: ["'It''s 2'!$B$1:$B$1"]});
      expect(other.style.fill.bgColor).to.deep.equal({argb: 'FF00FF00'});
      expect(rules['C2:C9'][0]).to.deep.include({
        type: 'colorScale',
        color: ['FFF8696B', 'FFFFEB84', 'FF63BE7B'].map(argb => ({argb})),
      });
      expect(rules['C2:C9'][0].cfvo.map(({type, value}) => [type, value])).to.deep.equal([
        ['min', undefined],
        ['percentile', 50],
        ['max', undefined],
      ]);
      expect(rules['D2:D9'][0].cfvo.map(({type}) => type)).to.deep.equal(['autoMin', 'autoMax']);
      expect(rules['D2:D9'][0]).to.deep.include({
        type: 'dataBar',
        color: {argb: 'FF638EC6'},
        minLength: 0,
        maxLength: 100,
        border: true,
        gradient: false,
        axisPosition: 'middle',
        direction: 'leftToRight',
        negativeBarColorSameAsPositive: false,
        borderColor: {argb: 'FF111111'},
        negativeFillColor: {argb: 'FFFF0000'},
        negativeBorderColor: {argb: 'FF222222'},
        axisColor: {argb: 'FF000000'},
      });
      expect(rules['E2:E9'][0]).to.deep.include({type: 'iconSet', iconSet: '3TrafficLights1', reverse: true});
      expect(rules['E2:E9'][0].cfvo[2]).to.deep.equal({type: 'percent', value: 67, gte: false});
      expect(rules['E2:E9'][0].showValue).to.not.equal(false);
      expect(rules['F2:F9'][0]).to.deep.include({type: 'top10', percent: true, bottom: true, rank: 10});
      expect(rules['I2:I9'][0]).to.deep.include({
        type: 'iconSet',
        showValue: false,
        icons: [
          {iconSet: 'NoIcons', iconId: 0},
          {iconSet: '3Stars', iconId: 1},
          {iconSet: '5Boxes', iconId: 4},
        ],
      });
    });

    each('has the data validations', sheet => {
      const whole = {
        type: 'whole',
        operator: 'between',
        formulae: [1, 10],
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        errorTitle: 'No',
        error: 'Wrong',
        promptTitle: 'Hint',
        prompt: '1 to 10',
      };
      expect(sheet.getCell('G2').dataValidation).to.deep.equal(whole);
      expect(sheet.getCell('G8').dataValidation).to.deep.equal(whole);
      expect(sheet.getCell('G7').dataValidation).to.equal(undefined);
      expect(sheet.getCell('H2').dataValidation).to.deep.include({type: 'list', formulae: ['"a,b,c"']});
      expect(sheet.getCell('I2').dataValidation).to.deep.include({type: 'list', formulae: ["'It''s 2'!$A$1:$A$4"]});
    });

    each('has the table and the names', (sheet, workbook) => {
      const {table} = sheet.getTable('Items');
      expect(table).to.deep.include({tableRef: 'A11:B14', totalsRow: true, headerRow: true});
      expect(table.columns[0]).to.include({name: 'Kind', totalsRowLabel: 'All'});
      expect(table.columns[1]).to.include({name: 'How many', totalsRowFunction: 'sum', calculatedColumnFormula: '3*4'});
      expect(table.style).to.include({theme: 'TableStyleMedium2', showFirstColumn: true, showRowStripes: true});
      expect(workbook.definedNames.model).to.deep.equal([{name: 'Rate', ranges: ["'It''s 2'!$B$1"]}]);
    });

    it('is saved with what is not in the model', async () => {
      const files = await texts(await both.now.xlsx.writeBuffer());
      const xml = files['xl/worksheets/sheet1.xml'];
      [
        '<protectedRange name="Open" sqref="B2:B4"/>',
        '<cellWatch r="B1"/>',
        '<ignoredError sqref="A2" ',
        '<xm:sqref>J2</xm:sqref>',
        '<xm:f>Data!$B$2:$D$2</xm:f>',
        '<inputCells r="B2" val="99"/>',
        '<brk id="5" ',
      ].forEach(part => expect(xml).to.include(part));
      expect(files['xl/workbook.xml']).to.match(/<definedName name="Local"[^>]*>(?:"|&quot;)a (?:""|&quot;&quot;)b/);
      expect(files['xl/tables/table1.xml']).to.include('<sortCondition descending="1" ref="B12:B13"/>');
      expect(files['xl/tables/table1.xml']).to.include('<customFilter val="50" operator="lessThan"/>');
      expect(Object.keys(files).filter(name => name.endsWith('.bin'))).to.deep.equal([]);
      expect(files['[Content_Types].xml']).to.not.include('binary');
    });
  });

  describe('of Excel', () => {
    const cellsOf = (sheet, addresses) => addresses.map(address => sheet.getCell(address).value);

    it('has dates, also those from 1904 on', async () => {
      const [usual, old] = [await load(read('date.xlsb')), await load(read('date_1904.xlsb'))];
      expect([usual, old].map(({properties}) => properties.date1904)).to.deep.equal([false, true]);
      [usual, old].forEach(({worksheets: [sheet]}) => {
        expect(cellsOf(sheet, ['A1', 'A2', 'B1'])).to.deep.equal([new Date('2021-01-01'), new Date('2021-01-02'), 15]);
      });
    });

    it('has merged cells', async () => {
      const [sheet] = (await load(read('merge_cells.xlsb'))).worksheets;
      expect(sheet.model.merges).to.deep.equal(['A1:B1', 'A2:A4', 'B2:D4']);
      expect(sheet.getCell('D4').value).to.equal('Chunk Merged');
    });

    it('has formulas. The cell next to each one says what Excel shows', async () => {
      const shown = {
        'formula_references.xlsb': ['C', 'D', 5],
        'formula_error_values.xlsb': ['A', 'B', 7],
        'formula_external_sheets.xlsb': ['B', 'A', 5],
      };
      for (const [name, [text, cells, count]] of Object.entries(shown)) {
        const workbook = await load(read(name));
        expect(workbook.warnings).to.deep.equal([]);
        const [sheet] = workbook.worksheets;
        for (let n = 1; n <= count; n++) {
          const {formula} = sheet.getCell(`${cells}${n}`);
          const usual = formula.replace('[1]', '[ext_a.xlsx]').replace('[2]', '[ext_b.xlsx]');
          expect(`=${usual}`).to.equal(sheet.getCell(`${text}${n}`).value);
        }
      }
    });

    it('keeps the sheets of macros', async () => {
      const workbook = await load(read('macro_sheets.xlsb'));
      expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(['Data']);
      const files = await texts(await workbook.xlsx.writeBuffer({bookType: 'xlsm'}).catch(() => workbook.xlsx.writeBuffer()));
      expect(files['xl/workbook.xml']).to.include('Data');
    });
  });

  describe('that has something else', () => {
    it('keeps the last result of a formula that nobody knows, with a warning', async () => {
      const unknown = B.formula(u8(0x7f));
      const file = withCells(
        row(0),
        record(9, cell(0), f64(7), u16(0), unknown),
        record(8, cell(1), str('text'), u16(0), unknown),
        record(9, cell(2), f64(8), u16(0), B.formula(B.int(8)))
      );
      const workbook = await load(file);
      const sheet = workbook.worksheets[1];
      expect(['A1', 'B1', 'C1'].map(address => sheet.getCell(address).value)).to.deep.equal([7, 'text', {formula: '8', result: 8}]);
      expect(featuresOf(workbook)).to.deep.equal([['formulas', "It's 2", 2]]);
    });

    it('knows the short cells, that go on from the last column', async () => {
      const [, sheet] = (await load(withCells(row(0), record(7, cell(1), u32(0)), record(18, u32(0), u32(1)), record(13, u32(0), i32((5 << 2) | 2))))).worksheets;
      expect(sheet.getRow(1).values.slice(1)).to.deep.equal([undefined, 'Name', ' two  spaces ', 5]);
    });

    it('says which sheet has a cell that is cut', async () => {
      const {message, part} = await errorOf(load(withCells(row(0), record(5, cell(0), u16(1)))));
      expect(message).to.equal('The file is damaged: xl/worksheets/sheet2.bin cannot be read (a cell is cut)');
      expect(part).to.equal('xl/worksheets/sheet2.bin');
    });

    it('is no .xlsb if there is an xl/workbook.xml too', async () => {
      const workbook = new ExcelJS.Workbook();
      workbook.addWorksheet('S').addRow([1]);
      const JSZip = require('jszip');
      const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
      zip.file('xl/workbook.bin', record(131));
      expect((await load(await zip.generateAsync({type: 'nodebuffer'}))).worksheets[0].getCell('A1').value).to.equal(1);
    });

    it('opens a file whose workbook has another name', async () => {
      const file = xlsbFile(parts => {
        ['xl/workbook.bin', 'xl/_rels/workbook.bin.rels'].forEach(name => {
          parts[name.replace('workbook', 'Book')] = parts[name];
          delete parts[name];
        });
        parts['_rels/.rels'] = parts['_rels/.rels'].replace('xl/workbook.bin', '/xl/Book.bin');
      });
      expect((await load(file)).worksheets.map(({name}) => name)).to.deep.equal(['Data', "It's 2", 'Hidden']);
    });

    it('says what it leaves out', async () => {
      const file = xlsbFile(parts => {
        const rels = 'xl/worksheets/_rels/sheet1.bin.rels';
        parts['xl/pivotTables/pivotTable1.bin'] = [record(1)];
        parts[rels] = parts[rels].replace('</Relationships>', B.rels([['rId9', 'pivotTable', '../pivotTables/pivotTable1.bin']]).replace(/^<Relationships[^>]*>/, ''));
      });
      const workbook = await load(file);
      expect(featuresOf(workbook)).to.deep.equal([['pivotTables', 'Data', 1]]);
      const files = await texts(await workbook.xlsx.writeBuffer());
      expect(Object.keys(files).filter(name => /pivot/i.test(name))).to.deep.equal([]);
    });
  });

  describe('from a file of somebody else', () => {
    const {readRows, listSheets} = ExcelJS;
    const rowsOf = async (source, options) => {
      const found = {};
      for await (const {sheet, rows, warnings} of readRows(source, options)) {
        (found[sheet.name] = found[sheet.name] || []).push(...rows.map(({values}) => Array.from(values).slice(1)));
        found.warnings = (found.warnings || 0) + warnings.length;
      }
      return found;
    };

    it('opens with its name too', async () => {
      const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-xlsb-')), 'a.xlsb');
      fs.writeFileSync(file, xlsbFile());
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.readFile(file);
      expect(workbook.worksheets).to.have.length(3);
    });

    it('is for readRows and listSheets', async () => {
      const file = xlsbFile();
      const {sheets, hasMacros} = await listSheets(file);
      expect(sheets.map(({name, state, type}) => [name, state, type])).to.deep.equal([
        ['Data', 'visible', 'worksheet'],
        ["It's 2", 'visible', 'worksheet'],
        ['Hidden', 'hidden', 'worksheet'],
      ]);
      expect(hasMacros).to.equal(false);
      expect((await listSheets(read('macro_sheets.xlsb'))).hasMacros).to.equal(true);
      const all = await rowsOf(file, {values: 'plain'});
      expect([all.Data[1], all["It's 2"], all.warnings]).to.deep.equal([[' two  spaces ', 12345, 123.45, 1.5], [[null, 7]], 0]);
      expect(await rowsOf(file, {sheets: ["It's 2"], values: 'plain'})).to.deep.equal({"It's 2": [[null, 7]], warnings: 0});
    });

    it('reads only the sheets that somebody wants', async () => {
      const file = xlsbFile(parts => {
        parts[SHEET] = parts[SHEET].map(bytes => (typeOf(bytes) === 5 ? record(5, u8(1)) : bytes));
      });
      expect((await listSheets(file)).sheets).to.have.length(3);
      expect(await rowsOf(file, {sheets: [3], values: 'plain'})).to.deep.equal({Hidden: [[null, 7]], warnings: 0});
      const {code, part} = await errorOf(rowsOf(file, {sheets: [1]}));
      expect([code, part]).to.deep.equal(['OXCEL_INVALID_FILE', SHEET]);
    });

    it('has the limits of readRows', async () => {
      expect((await errorOf(rowsOf(xlsbFile(), {maxRows: 3}))).code).to.equal('OXCEL_LIMIT');
      const far = withCells(row(1048575), record(5, cell(16383), f64(1)));
      expect((await errorOf(rowsOf(far, {maxCols: 100}))).code).to.equal('OXCEL_LIMIT');
    });

    it('is not for WorkbookReader, which says so', async () => {
      const {message} = await errorOf(stream(xlsbFile()));
      expect(message).to.equal('WorkbookReader (streaming) does not read an .xlsb. workbook.xlsx.read and readFile do');
    });

    it('never hangs or ends the process, whatever bytes it has', async () => {
      let seed = 7;
      const random = max => {
        seed = (seed * 48271) % 0x7fffffff;
        return seed % max;
      };
      const names = [SHEET, 'xl/styles.bin', 'xl/workbook.bin', 'xl/sharedStrings.bin', 'xl/tables/table1.bin'];
      for (let n = 0; n < 150; n++) {
        const file = xlsbFile(parts => {
          const name = names[n % names.length];
          const bytes = Buffer.concat(parts[name]);
          for (let i = 0; i <= n % 4; i++) bytes[random(bytes.length)] = random(256);
          parts[name] = n % 7 ? bytes : bytes.slice(0, random(bytes.length));
        });
        const error = await errorOf(load(file));
        if (error) expect(error.message, `file ${n}: ${error.stack}`).to.match(/^The file |^Cannot merge /);
      }
    }).timeout(60000);
  });
});
