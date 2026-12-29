// The .ods of LibreOffice and others: what oxcel reads and what it writes. LibreOffice made data/ods/libreoffice.ods, and it
// opens those of the second part with the same values, formats, rules and pages
const fs = require('fs');
const os = require('os');
const path = require('path');
const JSZip = require('jszip');
const {PassThrough} = require('stream');
const {expect} = require('chai');
const {load, texts, stream} = require('./files');
const {odsFile, row, cell, number, text, formula} = require('./ods-file');

const ExcelJS = verquire('exceljs');

const errorOf = promise =>
  promise.then(
    () => undefined,
    error => error
  );
const featuresOf = ({warnings}) => warnings.map(({feature, worksheet}) => (worksheet === undefined ? feature : `${feature} ${worksheet}`));
const PIXEL = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const folder = () => fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-ods-'));
// the values of the first sheet
const valuesOf = async options => {
  const {
    worksheets: [sheet],
  } = await load(await odsFile(options));
  const all = {};
  sheet.eachRow(own => own.eachCell(({address, value}) => (all[address] = value)));
  return all;
};
const toOds = workbook => workbook.xlsx.writeBuffer({format: 'ods'});

describe('oxcel: an .ods', () => {
  describe('that LibreOffice made', () => {
    let workbook;
    let sheet;
    before(async () => {
      workbook = await load(fs.readFileSync(path.join(__dirname, 'data/ods/libreoffice.ods')));
      [sheet] = workbook.worksheets;
    });

    it('has its values and formulas', () => {
      const values = {
        A1: 'Texto',
        A2: '  dois  espaços\ne linha',
        B2: 1234.5,
        C2: true,
        B4: 0.256,
        A5: 'mesclada',
        B7: {formula: 'A7&"x"', result: 'notax'},
        C3: {error: '#N/A'},
        D3: {formula: '1/0', result: {error: '#DIV/0!'}},
      };
      Object.keys(values).forEach(address => expect(sheet.getCell(address).value, address).to.deep.equal(values[address]));
      expect(sheet.getCell('D2').value.toISOString()).to.equal('2026-12-28T13:30:00.000Z');
      expect(sheet.getCell('B3').formula).to.equal('SUM(B2,1)*Outra!A1+IF(A1="x",1,2)');
      expect(sheet.getCell('A4').hyperlink).to.equal('https://example.com/a?b=1&c=2');
      expect(sheet.getCell('A7').note).to.equal('uma nota');
      expect(sheet.getCell('B8').value).to.include({formula: 'A8*2', shareType: 'array', ref: 'B8:B9'});
    });

    it('has its formats and texts with more than one font', () => {
      expect(sheet.getCell('A1').font).to.include({name: 'Arial', bold: true, size: 14});
      expect(sheet.getCell('B2').numFmt).to.equal('#,##0.00');
      expect(sheet.getCell('D2').numFmt).to.equal('dd/mm/yyyy hh:mm');
      expect(sheet.getCell('D4').numFmt).to.equal('[h]:mm:ss');
      expect(sheet.getCell('A5').fill).to.deep.equal({type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFFFF00'}});
      expect(sheet.getCell('A5').border.left.style).to.equal('double');
      expect(sheet.getCell('A2').alignment).to.include({wrapText: true, vertical: 'top', horizontal: 'center'});
      const {richText} = sheet.getCell('A3').value;
      expect(richText.map(({text: own}) => own)).to.deep.equal(['normal ', 'negrito', ' fim']);
      expect(richText[1].font).to.deep.include({bold: true, color: {argb: 'FFFF0000'}});
    });

    it('has its rules, its page and what it shows', () => {
      expect(sheet.model.merges).to.deep.equal(['A5:B6']);
      expect(sheet.getCell('E2').dataValidation).to.deep.include({type: 'list', formulae: ['"a,b,c"'], error: 'Não pode'});
      expect(sheet.getCell('E3').dataValidation).to.deep.include({type: 'whole', operator: 'between', formulae: [1, 10]});
      expect(sheet.conditionalFormattings.map(({ref, rules}) => [ref, rules.map(({type}) => type).join()])).to.deep.equal([
        ['B2:B9', 'cellIs,expression'],
        ['A8:A9', 'colorScale'],
        ['F1:F9', 'dataBar'],
        ['G1:G9', 'iconSet'],
        ['H1:H9', 'top10,containsText,aboveAverage'],
      ]);
      expect(sheet.pageSetup).to.include({orientation: 'landscape', scale: 80, printArea: 'A1:F20', printTitlesRow: '1:2', paperSize: 9});
      expect(sheet.autoFilter).to.equal('A1:D9');
      expect(sheet.getColumn(3).hidden).to.equal(true);
      expect([sheet.getRow(12).outlineLevel, sheet.getRow(13).outlineLevel, sheet.getRow(13).hidden]).to.deep.equal([1, 2, true]);
      expect(sheet.getImages()).to.have.length(1);
      expect(workbook.worksheets.map(({name, state}) => [name, state])).to.deep.equal([
        ['Dados', 'visible'],
        ['Outra', 'hidden'],
        ["It's 3 & <x>", 'visible'],
      ]);
      expect(workbook.definedNames.getRanges('Lista').ranges).to.deep.equal(['Outra!$A$1:$A$3']);
      expect(workbook.title).to.equal('Título');
      expect(featuresOf(workbook)).to.deep.equal([]);
    });

    it('becomes a good .xlsx', async () => {
      const again = await load(await workbook.xlsx.writeBuffer());
      expect(again.worksheets[0].getCell('B3').formula).to.equal(sheet.getCell('B3').formula);
      expect(again.worksheets[0].conditionalFormattings).to.have.length(5);
    });
  });

  describe('that others made', () => {
    it('has cells and rows that the file says once', async () => {
      const repeated = `<table:table-row table:number-rows-repeated="2">${number(5, {
        'table:number-columns-repeated': 2,
      })}</table:table-row>`;
      const far = `<table:table-row table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>`;
      expect(
        await valuesOf({sheets: {S: `${repeated}${row('<table:table-cell table:number-columns-repeated="3"/>', number(7))}${far}`}})
      ).to.deep.equal({A1: 5, B1: 5, A2: 5, B2: 5, D3: 7});
    });

    it('has each kind of value', async () => {
      const values = await valuesOf({
        sheets: {
          S: row(
            text('a<text:s text:c="3"/>b<text:tab/>c<text:line-break/>d'),
            cell({'office:value-type': 'string'}, '<text:p>one</text:p><text:p/><text:p>two</text:p>'),
            cell({'office:value-type': 'percentage', 'office:value': '0.5'}),
            cell({'office:value-type': 'currency', 'office:currency': 'BRL', 'office:value': '-1.5'}),
            cell({'office:value-type': 'boolean', 'office:boolean-value': 'false'}),
            cell({'office:value-type': 'string', 'office:string-value': 'only here'}),
            cell({}, '<text:p>no type</text:p>'),
            cell({'office:value-type': 'date', 'office:date-value': '2024-02-29'}),
            cell({'office:value-type': 'time', 'office:time-value': 'PT36H30M00S'}),
            cell(
              {
                'office:value-type': 'float',
                'office:value': '0',
                'table:formula': 'of:=1/0',
              },
              '<text:p>#DIV/0!</text:p>'
            )
          ),
        },
      });
      const {H1: day, I1: time, ...others} = values;
      expect(others).to.deep.equal({
        A1: 'a   b\tc\nd',
        B1: 'one\n\ntwo',
        C1: 0.5,
        D1: -1.5,
        E1: false,
        F1: 'only here',
        G1: 'no type',
        J1: {formula: '1/0', result: {error: '#DIV/0!'}},
      });
      expect([day.toISOString(), time.toISOString()]).to.deep.equal(['2024-02-29T00:00:00.000Z', '1899-12-31T12:30:00.000Z']);
    });

    it('has the days of 1904 if it says so', async () => {
      const workbook = await load(
        await odsFile({
          book: '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>',
          sheets: {S: row(cell({'office:value-type': 'date', 'office:date-value': '2024-02-29'}))},
        })
      );
      expect(workbook.properties.date1904).to.equal(true);
      expect(workbook.worksheets[0].getCell('A1').value.toISOString()).to.equal('2024-02-29T00:00:00.000Z');
    });

    const FORMULAS = {
      'of:=SUM([.A1:.B2];1)': 'SUM(A1:B2,1)',
      "of:=[$'My data'.$A$1]+[Other.B$2]": "'My data'!$A$1+Other!B$2",
      'of:=IF([.A1]="a;b";{1;2|3;4};TRUE())': 'IF(A1="a;b",{1,2;3,4},TRUE)',
      'of:=[.A1:.C3]![.B2:.D4]': 'A1:C3 B2:D4',
      'of:=COUNT([.A1]~[.B2])': 'COUNT(A1,B2)',
      'of:=COM.MICROSOFT.CONCAT([.A1])': '_xlfn.CONCAT(A1)',
      'of:=SUM([.A:.A];[.$1:.$2])': 'SUM(A:A,$1:$2)',
      'of:=[.#REF!]+1': '#REF!+1',
      'oooc:=SUM([.A1:.A2])': 'SUM(A1:A2)',
    };
    it('has the formulas as Excel writes them', async () => {
      const list = Object.keys(FORMULAS);
      const values = await valuesOf({sheets: {S: list.map(own => row(formula(own))).join(''), 'My data': '', Other: ''}});
      expect(list.map((own, i) => values[`A${i + 1}`].formula)).to.deep.equal(Object.values(FORMULAS));
    });

    it('has the last result of a formula that Excel does not have, and says so', async () => {
      const workbook = await load(await odsFile({sheets: {S: row(formula("of:=['file:///a.ods'#$Sheet1.A1]", 7))}}));
      expect(workbook.worksheets[0].getCell('A1').value).to.equal(7);
      expect(featuresOf(workbook)).to.deep.equal(['formulas S']);
    });

    it('opens with other prefixes, and with a mimetype in another place or none', async () => {
      const options = {sheets: {S: row(number(3))}};
      for (const more of [{isLast: true}, {mime: ''}]) expect(await valuesOf({...options, ...more})).to.deep.equal({A1: 3});
      const content = (await texts(await odsFile(options)))['content.xml'];
      const other = content.replace(/([<\s/])table:/g, '$1t:').replace('xmlns:table=', 'xmlns:t=');
      expect(other).to.include('<t:table t:name');
      expect(await valuesOf({parts: {'content.xml': other}})).to.deep.equal({A1: 3});
    });

    it('gives a sheet a name that Excel takes, also in the formulas', async () => {
      const name = 'A long name: with [everything] in it, and more';
      const workbook = await load(
        await odsFile({
          sheets: {
            [name]: row(number(1)),
            S: row(formula(`of:=['${name}'.A1]`)),
          },
        })
      );
      const [first, second] = workbook.worksheets;
      expect(first.name).to.have.length.below(32);
      expect(second.getCell('A1').formula).to.equal(`'${first.name}'!A1`);
    });

    it('has a limit for what it says once', async () => {
      const style =
        '<style:style style:name="ce1" style:family="table-cell"><style:table-cell-properties fo:background-color="#ff0000"/></style:style>';
      const empty =
        '<table:table-row table:number-rows-repeated="1000000"><table:table-cell table:style-name="ce1" table:number-columns-repeated="500"/></table:table-row>';
      const workbook = await load(await odsFile({styles: style, sheets: {S: empty}}));
      expect(workbook.worksheets[0].rowCount).to.be.below(2);
      expect(featuresOf(workbook)).to.deep.equal(['emptyCells S']);
      const full = `<table:table-row table:number-rows-repeated="1048576">${number(1, {
        'table:number-columns-repeated': 16384,
      })}</table:table-row>`;
      expect((await errorOf(load(await odsFile({sheets: {S: full}})))).code).to.equal('OXCEL_MEMORY');
      const wide = row('<table:table-cell table:number-columns-repeated="16384"/>', number(1));
      expect((await errorOf(load(await odsFile({sheets: {S: wide}})))).message).to.include('more than 16384 columns');
    });

    it('says what is wrong, and leaves the workbook as it was', async () => {
      const errors = {
        'a text document (.odt)': {
          mime: 'application/vnd.oasis.opendocument.text',
        },
        'has a password': {
          parts: {'META-INF/manifest.xml': '<a><manifest:encryption-data/></a>'},
        },
        'content.xml of the file cannot be read': {
          parts: {'content.xml': '<a><b></a>'},
        },
        'cannot be read: it has no sheets': {
          parts: {'content.xml': '<a/>'},
        },
        'an old .sxc file': {mime: 'application/vnd.sun.xml.calc'},
      };
      for (const [words, options] of Object.entries(errors)) {
        const workbook = new ExcelJS.Workbook();
        workbook.addWorksheet('Mine').getCell('A1').value = 1;
        const {message} = await errorOf(workbook.xlsx.load(await odsFile(options)));
        expect(message).to.include(words);
        expect(workbook.getWorksheet('Mine').getCell('A1').value).to.equal(1);
      }
    });

    it('warns of what is not kept', async () => {
      const shapes = '<table:shapes><draw:rect svg:width="1cm" svg:height="1cm"/></table:shapes>';
      const chart = '<draw:frame svg:width="1cm" svg:height="1cm"><draw:object xlink:href="./Object 1"/></draw:frame>';
      const workbook = await load(
        await odsFile({
          sheets: {S: shapes + row(cell({}, chart))},
          after: '<table:data-pilot-tables/>',
          parts: {'Basic/Standard/Module1.xml': '<a/>'},
        })
      );
      expect(featuresOf(workbook).sort()).to.deep.equal(['charts S', 'macros', 'pivotTables', 'shapes S']);
    });
  });

  describe('that oxcel writes', () => {
    // with something of each kind
    const make = () => {
      const workbook = new ExcelJS.Workbook();
      Object.assign(workbook, {creator: 'Ana', title: 'A title', keywords: 'a, b', company: 'Us'});
      const sheet = workbook.addWorksheet('My data', {
        properties: {tabColor: {argb: 'FFFF0000'}},
        views: [
          {
            state: 'frozen',
            xSplit: 1,
            ySplit: 2,
            zoomScale: 85,
            showGridLines: false,
          },
        ],
        pageSetup: {
          paperSize: 9,
          orientation: 'landscape',
          fitToPage: true,
          fitToWidth: 1,
          fitToHeight: 0,
          margins: {left: 0.5, right: 0.4, top: 1, bottom: 0.9, header: 0.3, footer: 0.2},
          printArea: 'A1:F20',
          printTitlesRow: '1:2',
          printTitlesColumn: 'A:A',
          horizontalCentered: true,
        },
      });
      sheet.headerFooter = {oddHeader: '&LLeft&C&"Arial,Bold"&14Middle&R&D', oddFooter: '&CPage &P of &N'};
      sheet.columns = [{width: 20}, {width: 12}, {width: 14, hidden: true}, {width: 11, style: {numFmt: '0.00'}}];
      const values = {
        A1: 'a & <b>',
        A2: '  two  spaces \n\tand a line ',
        A3: {
          richText: [
            {text: 'plain '},
            {
              text: 'bold',
              font: {bold: true, color: {argb: 'FFFF0000'}, size: 9, name: 'Arial'},
            },
          ],
        },
        A4: {text: 'link', hyperlink: 'https://example.com/?a=1&b=2', tooltip: 'a tip'},
        A5: {text: 'here', hyperlink: "#'My data'!B2"},
        B1: 1234.5,
        B2: true,
        B3: {error: '#N/A'},
        B4: {formula: 'SUM(B1,1)*\'Other one\'!A1&IF(A1="x",{1,2;3,4},"é")', result: 'ok'},
        B5: {formula: '1/0', result: {error: '#DIV/0!'}},
        B6: {formula: '_xlfn.CONCAT(A1:A2)', result: ''},
        B7: {formula: 'B1*{1;2}', result: 5, shareType: 'array', ref: 'B7:B8'},
        B9: {formula: 'B1=1', result: false},
        D1: 1.5,
        F1: new Date('2026-12-28T13:30:15.250Z'),
        F2: new Date('2026-12-28'),
        F3: new Date('1899-12-31T12:30:00Z'),
        F4: 0.256,
      };
      Object.keys(values).forEach(address => (sheet.getCell(address).value = values[address]));
      Object.entries({
        B1: '"R$" #,##0.00;[Red]-"R$" #,##0.00',
        F1: 'dd/mm/yyyy hh:mm:ss',
        F2: 'dddd, d "de" mmmm',
        F3: '[h]:mm',
        F4: '0.0%',
      }).forEach(([address, numFmt]) => (sheet.getCell(address).numFmt = numFmt));
      sheet.getCell('D5').style = {};
      sheet.getCell('D5').value = 7;
      const box = sheet.getCell('H1');
      box.style = {
        font: {name: 'Arial', size: 14, bold: true, italic: true, strike: true, underline: 'double', color: {argb: 'FF0000FF'}},
        fill: {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFFFF00'}},
        border: {
          top: {style: 'thin', color: {argb: 'FF00FF00'}},
          left: {style: 'double'},
          bottom: {style: 'dashed'},
          right: {style: 'thick'},
        },
        alignment: {horizontal: 'right', vertical: 'top', wrapText: true, textRotation: 45},
        protection: {locked: false},
      };
      sheet.mergeCells('H1:J3');
      sheet.mergeCells('L30:M31');
      sheet.getRow(1).height = 30;
      sheet.getRow(12).outlineLevel = 1;
      Object.assign(sheet.getRow(13), {outlineLevel: 2, hidden: true});
      sheet.getRow(15).addPageBreak();
      sheet.getRow(20).font = {bold: true};
      sheet.getCell('A6').note = 'a note\nof two lines';
      sheet.getCell('A7').value = 'x';
      sheet.getCell('A8').dataValidation = {type: 'list', allowBlank: true, formulae: ['"a,b,c"'], showErrorMessage: true, error: 'No'};
      sheet.dataValidations.add('E2:E1048576', {type: 'whole', operator: 'between', formulae: [1, 10], allowBlank: false});
      sheet.getCell('G2').dataValidation = {type: 'custom', formulae: ['G2>B1'], allowBlank: false};
      sheet.getCell('G3').dataValidation = {type: 'textLength', operator: 'lessThan', formulae: [5], allowBlank: true};
      const bold = {font: {bold: true}};
      sheet.addConditionalFormatting({
        ref: 'B1:B9 D1:D9',
        rules: [
          {
            type: 'cellIs',
            operator: 'between',
            priority: 1,
            formulae: [1, 5],
            style: {fill: {type: 'pattern', pattern: 'solid', bgColor: {argb: 'FFFFC7CE'}}},
          },
          {
            type: 'expression',
            priority: 2,
            formulae: ['$A1="x"'],
            style: bold,
          },
          {
            type: 'top10',
            rank: 3,
            percent: true,
            bottom: true,
            priority: 3,
            style: bold,
          },
          {
            type: 'containsText',
            operator: 'containsText',
            text: 'a"b',
            priority: 4,
            style: bold,
          },
          {
            type: 'timePeriod',
            timePeriod: 'last7Days',
            priority: 5,
            style: bold,
          },
          {type: 'duplicateValues', priority: 6, style: bold},
          {
            type: 'aboveAverage',
            aboveAverage: false,
            priority: 7,
            style: bold,
          },
        ],
      });
      sheet.addConditionalFormatting({
        ref: 'F1:F9',
        rules: [
          {
            type: 'colorScale',
            priority: 8,
            cfvo: [{type: 'min'}, {type: 'percentile', value: 50}, {type: 'max'}],
            color: ['FFF8696B', 'FFFFEB84', 'FF63BE7B'].map(argb => ({argb})),
          },
          {
            type: 'iconSet',
            priority: 9,
            iconSet: '3Arrows',
            cfvo: [0, 33, 67].map(value => ({type: 'percent', value})),
          },
          {
            type: 'dataBar',
            priority: 10,
            cfvo: [{type: 'num', value: 1}, {type: 'max'}],
            color: {argb: 'FF638EC6'},
            gradient: false,
          },
        ],
      });
      sheet.autoFilter = 'A1:D9';
      sheet.addImage(workbook.addImage({base64: `data:image/png;base64,${PIXEL}`, extension: 'png'}), {
        tl: {col: 5.5, row: 10},
        ext: {width: 60, height: 40},
      });
      const other = workbook.addWorksheet('Other one', {state: 'hidden'});
      other.getCell('A1').value = 2;
      other.getCell('XFD1048576').value = 'the end';
      workbook.definedNames.add("'Other one'!$A$1:$A$3", 'List');
      return workbook;
    };
    let written;
    let again;
    let buffer;
    before(async () => {
      written = make();
      buffer = await toOds(written);
      again = await load(buffer);
    });

    // Excel makes a table of a range with a name, and tells that the file is damaged if there are merged cells in it
    it('has a filter without a name', async () => {
      const {files} = await JSZip.loadAsync(buffer);
      const xml = await files['content.xml'].async('string');
      const [range] = /<table:database-range [^>]*A1:[^>]*>/.exec(xml);
      expect(range).to.include('table:display-filter-buttons="true"').and.not.include('table:name');
    });

    it('has the same values, formulas and formats', () => {
      const cellsOf = ({worksheets}) => {
        const all = {};
        worksheets.forEach(sheet =>
          sheet.eachRow(own =>
            own.eachCell(({address, value, numFmt, hyperlink, note}) => {
              all[`${sheet.name}!${address}`] = JSON.parse(JSON.stringify({value, numFmt, hyperlink, note}));
            })
          )
        );
        return all;
      };
      const [a, b] = [cellsOf(written), cellsOf(again)];
      // the text of a cell has all of its font here
      b['My data!A3'].value.richText[1].font = a['My data!A3'].value.richText[1].font;
      a['My data!B1'].numFmt = '"R$ "#,##0.00;[Red]"-R$ "#,##0.00';
      expect(b).to.deep.equal(a);
    });

    it('has the same looks', () => {
      const [a, b] = [written, again].map(({worksheets}) => worksheets[0]);
      const {style} = b.getCell('H1');
      const black = {argb: 'FF000000'};
      const {left, bottom, right, top} = a.getCell('H1').border;
      expect(style).to.deep.equal({
        ...a.getCell('H1').style,
        protection: {locked: false, hidden: false},
        border: {top, left: {...left, color: black}, bottom: {...bottom, color: black}, right: {...right, color: black}},
      });
      expect(b.getCell('D5').numFmt).to.equal(undefined);
      expect(b.getCell('D40').numFmt).to.equal('0.00');
      expect(b.getRow(20).getCell(9).font.bold).to.equal(true);
      expect(b.model.merges.sort()).to.deep.equal(['H1:J3', 'L30:M31']);
      expect([1, 2, 3, 4].map(i => Math.round(b.getColumn(i).width))).to.deep.equal([20, 12, 14, 11]);
      expect(b.getColumn(3).hidden).to.equal(true);
      expect([b.getRow(1).height, b.getRow(2).height]).to.deep.equal([30, undefined]);
      expect([b.getRow(12).outlineLevel, b.getRow(13).outlineLevel, b.getRow(13).hidden]).to.deep.equal([1, 2, true]);
      expect(b.rowBreaks.map(({id}) => id)).to.deep.equal([15]);
      expect(b.properties.tabColor).to.deep.equal({argb: 'FFFF0000'});
    });

    it('has the same rules', () => {
      const [a, b] = [written, again].map(({worksheets}) => worksheets[0]);
      expect(b.dataValidations.model).to.deep.equal({
        A8: a.getCell('A8').dataValidation,
        G2: {type: 'custom', formulae: ['G2>B1']},
        G3: a.getCell('G3').dataValidation,
        'E2:E1048576': {
          type: 'whole',
          operator: 'between',
          formulae: [1, 10],
        },
      });
      const plain = ({conditionalFormattings}) =>
        conditionalFormattings.map(({ref, rules}) => [
          ref,
          rules.map(
            ({
              type,
              operator,
              timePeriod,
              text: words,
              rank,
              percent,
              bottom,
              aboveAverage,
              iconSet,
              gradient,
              cfvo,
              color,
              formulae,
              style,
            }) =>
              JSON.parse(
                JSON.stringify({
                  type,
                  operator,
                  timePeriod,
                  words,
                  rank,
                  percent,
                  bottom,
                  aboveAverage,
                  iconSet,
                  gradient,
                  cfvo,
                  color,
                  style,
                  formulae: formulae && formulae.map(String),
                })
              )
          ),
        ]);
      expect(plain(b)).to.deep.equal(plain(a));
    });

    it('has the same pages, views, names, pictures and properties', () => {
      const [a, b] = [written, again].map(({worksheets}) => worksheets[0]);
      const {fitToHeight, printTitlesColumn, margins} = b.pageSetup;
      expect([fitToHeight, printTitlesColumn, margins]).to.deep.equal([0, 'A:A', a.pageSetup.margins]);
      ['paperSize', 'orientation', 'fitToPage', 'fitToWidth', 'printArea', 'printTitlesRow', 'horizontalCentered'].forEach(key =>
        expect(b.pageSetup[key], key).to.equal(a.pageSetup[key])
      );
      expect([b.headerFooter.oddHeader, b.headerFooter.oddFooter]).to.deep.equal([a.headerFooter.oddHeader, a.headerFooter.oddFooter]);
      expect(b.views[0]).to.include({state: 'frozen', xSplit: 1, ySplit: 2, zoomScale: 85, showGridLines: false});
      expect(b.autoFilter).to.equal('A1:D9');
      const [{range, imageId}] = b.getImages();
      expect(range.ext).to.deep.equal({width: 60, height: 40});
      expect([range.tl.nativeCol, range.tl.nativeRow]).to.deep.equal([5, 10]);
      expect(again.getImage(imageId).buffer.toString('base64')).to.equal(PIXEL);
      expect(again.definedNames.getRanges('List').ranges).to.deep.equal(["'Other one'!$A$1:$A$3"]);
      expect(again.worksheets[1].state).to.equal('hidden');
      ['creator', 'title', 'keywords', 'company'].forEach(key => expect(again[key], key).to.equal(written[key]));
      expect([featuresOf(written), featuresOf(again)]).to.deep.equal([[], []]);
    });

    it('starts with its type, that is not compressed, and says all its files', async () => {
      expect(buffer.toString('latin1', 30, 84)).to.equal('mimetypeapplication/vnd.oasis.opendocument.spreadsheet');
      const files = await texts(buffer);
      const listed = [...files['META-INF/manifest.xml'].matchAll(/full-path="([^"]*)"/g)].map(([, name]) => name);
      expect(listed.sort()).to.deep.equal(['/', ...Object.keys(files).filter(name => !/^(?:mimetype|META-INF.*)$/.test(name))].sort());
    });

    it('gets its format from the name of the file or from the options', async () => {
      const [a, b] = ['a.ods', 'b.ods'].map(name => path.join(folder(), name));
      const workbook = make();
      await workbook.xlsx.writeFile(a);
      await workbook.xlsx.writeFile(b, {format: 'xlsx'});
      expect(Object.keys(await texts(fs.readFileSync(a)))).to.include('content.xml');
      expect(Object.keys(await texts(fs.readFileSync(b)))).to.include('xl/workbook.xml');
      const target = new PassThrough();
      const chunks = [];
      target.on('data', chunk => chunks.push(chunk));
      await workbook.xlsx.write(target, {format: 'ods', zip: {compression: 'STORE'}});
      expect((await load(Buffer.concat(chunks))).worksheets[0].getCell('B1').value).to.equal(1234.5);
      expect((await errorOf(workbook.xlsx.writeBuffer({format: 'pdf'}))).message).to.include("It can be 'xlsx' or 'ods'");
      expect((await errorOf(workbook.xlsx.writeBuffer({format: 'ods', password: 'a'}))).message).to.include(
        'does not write an .ods with a password'
      );
    });

    it('has the tables as ranges, and their formulas with cells', async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('S');
      sheet.addTable({
        name: 'Sales',
        ref: 'B2',
        totalsRow: true,
        columns: [
          {name: 'Item', totalsRowLabel: 'All'},
          {name: 'Price', totalsRowFunction: 'sum'},
        ],
        rows: [
          ['a', 1],
          ['b', 2],
        ],
      });
      sheet.getCell('E3').value = {formula: 'SUM(Sales[Price])', result: 3};
      sheet.getCell('E4').value = {formula: 'Sales[[#This Row],[Price]]*2', result: 4};
      const [read] = (await load(await toOds(workbook))).worksheets;
      expect(['B2', 'C4', 'C5', 'E3', 'E4'].map(address => read.getCell(address).formula || read.getCell(address).value)).to.deep.equal([
        'Item',
        2,
        'SUBTOTAL(109,S!$C$3:$C$4)',
        'SUM(S!$C$3:$C$4)',
        'S!$C$4*2',
      ]);
      expect(read.autoFilter).to.equal('B2:C5');
      expect(featuresOf(workbook)).to.deep.equal(['tables S']);
      // nothing of the workbook is another one now
      expect(sheet.getCell('E3').formula).to.equal('SUM(Sales[Price])');
    });

    it('says what is not in it', async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('S', {state: 'veryHidden'});
      workbook.addWorksheet('T');
      sheet.getCell('A1').value = {formula: '[1]Other!A1', result: 5};
      sheet.getCell('A2').fill = {type: 'pattern', pattern: 'darkUp', fgColor: {argb: 'FF000000'}, bgColor: {argb: 'FFFFFFFF'}};
      sheet.getCell('A3').fill = {
        type: 'gradient',
        gradient: 'angle',
        degree: 0,
        stops: [
          {position: 0, color: {argb: 'FFFF0000'}},
          {position: 1, color: {argb: 'FF00FF00'}},
        ],
      };
      await sheet.protect('secret');
      const read = await load(await toOds(workbook));
      expect(featuresOf(workbook).sort()).to.deep.equal(['formulas S', 'gradients', 'patterns', 'protection S', 'veryHidden S']);
      const [first] = read.worksheets;
      expect(first.getCell('A1').value).to.equal(5);
      expect([first.getCell('A2'), first.getCell('A3')].map(({fill}) => fill.fgColor.argb)).to.deep.equal(['FF808080', 'FFFF0000']);
      expect(first.sheetProtection.sheet).to.equal(true);
    });

    it('is the workbook at the moment of the call', async () => {
      const workbook = new ExcelJS.Workbook();
      const own = workbook.addWorksheet('S').getCell('A1');
      own.value = 1;
      const promise = toOds(workbook);
      own.value = 2;
      expect((await load(await promise)).worksheets[0].getCell('A1').value).to.equal(1);
    });
  });

  describe('from a file of somebody else', () => {
    const {readRows, listSheets} = ExcelJS;
    const rowsOf = async (source, options) => {
      const found = {};
      for await (const {sheet, rows} of readRows(source, options)) {
        (found[sheet.name] = found[sheet.name] || []).push(...rows.map(({values}) => Array.from(values).slice(1)));
      }
      return found;
    };
    const style = '<style:style style:name="ta1" style:family="table"><style:table-properties table:display="false"/></style:style>';
    const fileOf = () =>
      odsFile({
        styles: style,
        sheets:
          `<table:table table:name="A">${row(number(1), text('a'))}${row(number(2))}</table:table>` +
          `<table:table table:name="B" table:style-name="ta1">${row(number(3))}</table:table>`,
      });

    it('is for readRows and listSheets', async () => {
      const file = await fileOf();
      const {sheets, hasMacros} = await listSheets(file);
      expect(sheets.map(({name, state, type}) => [name, state, type])).to.deep.equal([
        ['A', 'visible', 'worksheet'],
        ['B', 'hidden', 'worksheet'],
      ]);
      expect(hasMacros).to.equal(false);
      expect(await rowsOf(file)).to.deep.equal({A: [[1, 'a'], [2]], B: [[3]]});
      expect(await rowsOf(file, {sheets: ['B']})).to.deep.equal({B: [[3]]});
    });

    it('has the limits of readRows', async () => {
      for (const options of [{maxRows: 1}, {maxCols: 1}, {maxSheets: 1}]) {
        expect((await errorOf(rowsOf(await fileOf(), options))).code).to.equal('OXCEL_LIMIT');
      }
    });

    it('is not for WorkbookReader, which says so', async () => {
      const {message} = await errorOf(stream(await fileOf()));
      expect(message).to.equal('WorkbookReader (streaming) does not read an .ods. workbook.xlsx.read and readFile do');
    });

    it('never hangs, whatever is in it', async () => {
      const zip = await JSZip.loadAsync(fs.readFileSync(path.join(__dirname, 'data/ods/libreoffice.ods')));
      const content = await zip.file('content.xml').async('string');
      let seed = 7;
      const random = max => {
        seed = (seed * 48271) % 0x7fffffff;
        return seed % max;
      };
      const VALUES = ['', '-1', '1e308', '99999999999', 'of:=', '[.A1', '$', "'"];
      for (let n = 0; n < 60; n++) {
        const at = random(content.length);
        const changed = content.slice(0, at) + content.slice(at).replace(/="[^"]*"/, `="${VALUES[random(VALUES.length)]}"`);
        zip.file('content.xml', n % 10 ? changed : content.slice(0, at));
        const error = await errorOf(load(await zip.generateAsync({type: 'nodebuffer'})));
        if (error) expect(error.message).to.match(/^The (?:part|file) |^A sheet has more|limit|more than/);
      }
    }).timeout(30000);
  });
});
