// Data validations: large ranges, ranges that make no sense, and formulas.
const {PassThrough} = require('stream');
const {SHEET, load, patch, xmlOf} = require('./patch');

const ExcelJS = verquire('exceljs');

const LIST = '<formula1>"a,b"</formula1>';

const book = () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S');
  sheet.getCell('A1').value = 1;
  return {workbook, sheet};
};

// a file with these <dataValidation>
const file = async (...rules) =>
  patch(await book().workbook.xlsx.writeBuffer(), {
    [SHEET]: xml =>
      xml.replace(
        '</sheetData>',
        `</sheetData><dataValidations count="${rules.length}">${rules.join('')}</dataValidations>`
      ),
  });
const rule = (sqref, content = LIST, type = 'list') =>
  `<dataValidation type="${type}" allowBlank="1" sqref="${sqref}">${content}</dataValidation>`;

const rulesOf = async source => {
  const xml = await xmlOf(source);
  return (xml.match(/<dataValidation .*?(<\/dataValidation>|\/>)/g) || []).map(element => [
    /sqref="([^"]*)"/.exec(element)[1],
    ...(element.match(/<formula\d>.*?<\/formula\d>/g) || []).map(text => text.replace(/<.*?>/g, '').replace(/&quot;/g, '"').replace(/&apos;/g, "'")),
  ]);
};
const list = (...formulae) => ({type: 'list', allowBlank: true, formulae});

describe('data validations', () => {
  describe('of whole columns', () => {
    it('take no memory for each cell', async () => {
      const workbook = await load(await file(rule('A2:H1048576')));
      const [sheet] = workbook.worksheets;
      expect(Object.keys(sheet.dataValidations.model)).to.deep.equal(['A2:H1048576']);
      expect(await rulesOf(workbook)).to.deep.equal([['A2:H1048576', '"a,b"']]);
    });

    it('are there for each cell', async () => {
      const [sheet] = (await load(await file(rule('A2:H1048576')))).worksheets;
      expect(sheet.getCell('A1').dataValidation).to.equal(undefined);
      expect(sheet.getCell('I2').dataValidation).to.equal(undefined);
      expect(sheet.getCell('H900000').dataValidation).to.deep.equal(list('"a,b"'));
      expect(sheet.dataValidations.model.C77).to.deep.equal(list('"a,b"'));
      expect('C77' in sheet.dataValidations.model).to.equal(true);
      expect('C1' in sheet.dataValidations.model).to.equal(false);
    });

    it('have a limit for many ranges together, in all the sheets', async () => {
      const rules = Array.from({length: 300}, (_, i) => rule(`${'ABC'[i % 3]}${i * 3000 + 1}:${'ABC'[i % 3]}${i * 3000 + 3000}`));
      const [sheet] = (await load(await file(...rules))).worksheets;
      expect(Object.keys(sheet.dataValidations.model).length).to.be.below(200500);
      expect(sheet.getCell('C890000').dataValidation).to.deep.equal(list('"a,b"'));
    });

    it('take a rule of one cell, and lose one', async () => {
      const workbook = await load(await file(rule('A2:C1048576')));
      const [sheet] = workbook.worksheets;
      sheet.getCell('B10').dataValidation = list('"c"');
      sheet.getCell('C1048576').dataValidation = undefined;
      sheet.dataValidations.remove('A2');
      delete sheet.dataValidations.model.A3;
      ['A2', 'A3', 'C1048576'].forEach(address =>
        expect(sheet.getCell(address).dataValidation, address).to.equal(undefined)
      );
      expect((await rulesOf(workbook)).sort()).to.deep.equal([
        ['A4:A1048576', '"a,b"'],
        ['B10', '"c"'],
        ['B11:B1048576', '"a,b"'],
        ['B2:B9', '"a,b"'],
        ['C2:C1048575', '"a,b"'],
      ]);
    });

    it('go to another sheet', async () => {
      const workbook = await load(await file(rule('A2:A1048576')));
      const copy = workbook.addWorksheet('copy');
      copy.dataValidations.model = workbook.worksheets[0].dataValidations.model;
      expect(copy.getCell('A5').dataValidation).to.deep.equal(list('"a,b"'));
      const other = workbook.addWorksheet('other');
      other.dataValidations.model = JSON.parse(JSON.stringify(copy.dataValidations.model));
      expect(other.getCell('A5').dataValidation).to.deep.equal(list('"a,b"'));
      expect((await xmlOf(workbook, 'xl/worksheets/sheet3.xml')).match(/sqref="[^"]*"/g)).to.deep.equal(['sqref="A2:A1048576"']);
    });

    it('can be added, in any form that Excel knows', async () => {
      const {workbook, sheet} = book();
      sheet.dataValidations.add('A:A', list('"a"'));
      sheet.dataValidations.add('$C$2:$D$9', list('"b"'));
      sheet.dataValidations.add('F9:E2 H1', list('"c"'));
      expect(sheet.getCell('A7').dataValidation).to.deep.equal(list('"a"'));
      expect(sheet.getCell('H1').dataValidation).to.deep.equal(list('"c"'));
      expect(await rulesOf(workbook)).to.deep.equal([
        ['A1:A1048576', '"a"'],
        ['C2:D9', '"b"'],
        ['E2:F9', '"c"'],
        ['H1', '"c"'],
      ]);
    });

    it('of whole rows', async () => {
      const {workbook, sheet} = book();
      sheet.dataValidations.model['21:20'] = list('"d"');
      expect(await rulesOf(workbook)).to.deep.equal([['A20:XFD21', '"d"']]);
    });

    it('refuse a range that is not one, when they are written', async () => {
      const {workbook, sheet} = book();
      sheet.dataValidations.add('A1:B', list('"a"'));
      let message;
      await workbook.xlsx.writeBuffer().catch(error => (message = error.message));
      expect(message).to.equal('Invalid range in data validations: A1:B');
    });
  });

  it('leave out a range of a file that is not one', async () => {
    const wrong = ['A2:8-3', 'A2:83333-3333', 'A2:300-3', 'A1048577', 'XFE1', 'A0', 'A1:B2:C3', '', 'x'];
    const workbook = await load(await file(rule(`B1 ${wrong.join(' ')} C1:C2`), ...wrong.map(sqref => rule(sqref))));
    expect(Object.keys(workbook.worksheets[0].dataValidations.model)).to.deep.equal(['B1', 'C1', 'C2']);
  });

  it('of many cells become one range', async () => {
    const {workbook, sheet} = book();
    for (let row = 5; row <= 14; row++) sheet.getCell(`C${row}`).dataValidation = list('"a,b"');
    for (let row = 9; row <= 12; row++) sheet.getCell(`AA${row}`).dataValidation = list('"a,b"');
    sheet.getCell('AB9').dataValidation = list('"a,b"');
    expect(await rulesOf(workbook)).to.deep.equal([
      ['AA9:AA12', '"a,b"'],
      ['AB9', '"a,b"'],
      ['C5:C14', '"a,b"'],
    ]);
  });

  it('do not write a cell without a rule', async () => {
    const {workbook, sheet} = book();
    sheet.getCell('A1').dataValidation = list('"a"');
    sheet.getCell('A2').dataValidation = undefined;
    sheet.getCell('A1').dataValidation = null;
    expect(await xmlOf(workbook)).not.to.contain('dataValidation');
  });

  describe('with a formula', () => {
    const formulaOf = async (type, formula) => {
      const workbook = await load(await file(rule('A1', `<formula1>${formula}</formula1>`, type)));
      const [value] = workbook.worksheets[0].getCell('A1').dataValidation.formulae;
      const [[, written]] = await rulesOf(workbook);
      return [value, written];
    };

    it('of a file keep it', async () => {
      for (const type of ['whole', 'decimal', 'textLength', 'date', 'time']) {
        for (const formula of ['L26', '$B$1', 'TODAY()', '2*3', 'Other!A1+1', 'first_day', '45000+30']) {
          expect(await formulaOf(type, formula), type).to.deep.equal([formula, formula]);
        }
      }
    });

    it('of a file still have numbers and dates', async () => {
      expect(await formulaOf('whole', '15')).to.deep.equal([15, '15']);
      expect(await formulaOf('whole', '1E3')).to.deep.equal([1000, '1000']);
      expect(await formulaOf('decimal', '-1.5')).to.deep.equal([-1.5, '-1.5']);
      expect(await formulaOf('date', '42370.5')).to.deep.equal([new Date('2016-01-01T12:00:00Z'), '42370.5']);
    });

    const written = async (type, formula) => {
      const {workbook, sheet} = book();
      sheet.getCell('A1').dataValidation = {type, operator: 'lessThan', formulae: [formula]};
      return (await rulesOf(workbook))[0][1];
    };

    it('take a date or a formula for a date', async () => {
      expect(await written('date', new Date('2016-01-01'))).to.equal('42370');
      expect(await written('date', '2016-01-01')).to.equal('42370');
      expect(await written('date', '2016-01-01T12:00:00Z')).to.equal('42370.5');
      expect(await written('date', Date.UTC(2016, 0, 1))).to.equal('42370');
      expect(await written('date', 'Fri, 01 Jan 2016 00:00:00 GMT')).to.equal('42370');
      for (const text of [`${new Date(2016, 0, 1)}`, '01/02/2016', 'Jan 1, 2016', 'January-01-2016']) {
        const days = 25569 + new Date(text).getTime() / 86400000;
        expect(+(await written('date', text)), text).to.be.closeTo(days, 1e-6);
      }
      for (const formula of ['NOW()', '$B$1', 'B1', 'B1+30', 'TODAY()-7', "'My sheet'!B2", 'first_day', 'day1+1', 'DATE(2016,1,1)']) {
        expect(await written('date', formula)).to.equal(formula);
      }
      expect(await written('date', '=TODAY()')).to.equal('TODAY()');
    });

    it('take a time', async () => {
      expect(await written('time', '06:00')).to.equal('0.25');
      expect(await written('time', '18:00:00')).to.equal('0.75');
      expect(+(await written('time', '23:59'))).to.be.closeTo(1439 / 1440, 1e-12);
      expect(await written('time', new Date('2020-05-05T12:00:00Z'))).to.equal('0.5');
      expect(await written('time', 0.25)).to.equal('0.25');
      expect(await written('time', 'B1')).to.equal('B1');
    });

    it('do not become one rule when only the date is different', async () => {
      const {workbook, sheet} = book();
      sheet.getCell('A1').dataValidation = {type: 'date', formulae: [new Date('2016-01-01')]};
      sheet.getCell('A2').dataValidation = {type: 'date', formulae: [new Date('2016-01-02')]};
      expect(await rulesOf(workbook)).to.deep.equal([['A1', '42370'], ['A2', '42371']]);
    });
  });

  // in a file, a relative formula belongs to the first cell of the range
  describe('with a relative formula', () => {
    const custom = (sqref, formula) => rule(sqref, `<formula1>${formula}</formula1>`, 'custom');

    it('of a file stay the same', async () => {
      const rules = [['A2:A30', 'B2>0'], ['C2:C5', 'D2>0'], ['C6:C9', 'D2>0'], ['F5 H2:H3', 'A1>0']];
      const workbook = await load(await file(...rules.map(([sqref, formula]) => custom(sqref, formula.replace('>', '&gt;')))));
      expect((await rulesOf(workbook)).map(([sqref, formula]) => [sqref, formula.replace('&gt;', '>')])).to.deep.equal(rules);
    });

    it('go with the rest of a range that loses its first cells', async () => {
      const formula = 'AND(B2=$B$2,COUNTIF(A:A,A2)=1,"B2"&lt;&gt;C$2,\'B2 x\'!$B2,LOG10(B2),T[B2])';
      const moved = 'AND(B4=$B$2,COUNTIF(A:A,A4)=1,"B2"&lt;&gt;C$2,\'B2 x\'!$B4,LOG10(B4),T[B2])';
      for (const last of [30, 1048576]) {
        const workbook = await load(await file(custom(`A2:A${last}`, formula)));
        const [sheet] = workbook.worksheets;
        sheet.getCell('A2').dataValidation = undefined;
        sheet.getCell('A3').dataValidation = list('"a"');
        expect((await rulesOf(workbook)).sort()).to.deep.equal([['A3', '"a"'], [`A4:A${last}`, moved]]);
      }
    });
  });

  describe('with the values of a list in the formula', () => {
    const listOf = length => `"${'a'.repeat(length)}"`;
    const MESSAGE = 'The list of the data validation in B2 has 256 characters, and Excel takes 255';

    it('can have as many characters as Excel takes', async () => {
      const {workbook, sheet} = book();
      sheet.getCell('B2').dataValidation = list(listOf(255));
      // two quotes are one character
      sheet.getCell('B3').dataValidation = list(`"${'""'.repeat(255)}"`);
      sheet.getCell('B4').dataValidation = list(`INDIRECT("${'a'.repeat(300)}")`);
      sheet.getCell('B5').dataValidation = {type: 'custom', formulae: [listOf(300)]};
      expect((await rulesOf(workbook)).length).to.equal(4);
      sheet.getCell('B2').dataValidation = list(listOf(256));
      const error = await workbook.xlsx.writeBuffer().catch(e => e);
      expect(error.message).to.contain(MESSAGE);
      expect(error.message).to.contain("formulae: ['$D$1:$D$20']");
    });

    it('keep a longer one of a file, until it changes', async () => {
      const workbook = await load(await file(rule('A1:A9', `<formula1>${listOf(300)}</formula1>`)));
      const [sheet] = workbook.worksheets;
      sheet.getCell('C1').dataValidation = sheet.getCell('A1').dataValidation;
      sheet.getCell('A1').dataValidation.error = 'other';
      expect((await rulesOf(workbook)).map(([, formula]) => formula)).to.deep.equal([listOf(300), listOf(300)]);
      sheet.getCell('B2').dataValidation = list(listOf(256));
      expect((await workbook.xlsx.writeBuffer().catch(e => e)).message).to.contain(MESSAGE);
      sheet.getCell('B2').dataValidation = undefined;
      sheet.getCell('A1').dataValidation.formulae[0] = listOf(299);
      expect((await workbook.xlsx.writeBuffer().catch(e => e)).message).to.contain('has 299 characters');
    });

    it('have the same limit in the streaming writer', async () => {
      const stream = new PassThrough();
      stream.resume();
      const writer = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
      writer.addWorksheet('S').getCell('B2').dataValidation = list(listOf(256));
      const error = await writer.commit().then(() => undefined, e => e);
      expect(error && error.message).to.contain(MESSAGE);
    });
  });

  it('keep a list without its arrow, and the input method', async () => {
    const attributes = 'type="list" allowBlank="1" showDropDown="1" imeMode="hiragana"';
    const workbook = await load(await file(`<dataValidation ${attributes} sqref="B1:B9">${LIST}</dataValidation>`));
    const {dataValidation} = workbook.worksheets[0].getCell('B2');
    expect(dataValidation).to.include({showDropDown: true, imeMode: 'hiragana'});
    const other = book();
    other.sheet.getCell('A1').dataValidation = dataValidation;
    const all = await Promise.all([workbook, other.workbook].map(source => xmlOf(source)));
    all.forEach(xml => {
      expect(xml).to.contain(' showDropDown="1"');
      expect(xml).to.contain(' imeMode="hiragana"');
    });
  });

  it('take no time for a text made to be slow', async () => {
    const LENGTH = 100000;
    const {workbook, sheet} = book();
    const start = Date.now();
    ['[', '"', "'", '[a', '$', 'A1', 'A:', '1', 'a ', ' '].forEach((text, i) => {
      const long = text.repeat(LENGTH / text.length);
      // the rule of the second cell is the first one moved, or not
      ['', '!', 'x'].forEach((end, j) => {
        const cells = [1, 2].map(row => sheet.getCell(row, i * 3 + j + 1));
        cells.forEach(cell => (cell.dataValidation = {type: ['whole', 'date', 'time'][j], operator: 'equal', formulae: [long + end]}));
      });
    });
    const buffer = await workbook.xlsx.writeBuffer();
    await load(await file(rule('A1:B9', `<formula1>${'1'.repeat(LENGTH)}x</formula1>`, 'whole')));
    await load(await file(rule('A1:B9', `<formula1>${'['.repeat(LENGTH)}</formula1>`, 'whole')));
    const again = await load(buffer);
    again.worksheets[0].dataValidations.remove('A1');
    await again.xlsx.writeBuffer();
    // it was more than a minute, and a busy computer takes longer
    expect(Date.now() - start).to.be.below(15000);
  });

  // Excel writes a rule here when it looks at another sheet
  describe('of the extensions of Excel', () => {
    const extension = (sqref, formula, type = 'list') =>
      `<x14:dataValidation type="${type}" allowBlank="1" showErrorMessage="1" xr:uid="{1}"><x14:formula1><xm:f>${formula}</xm:f></x14:formula1><xm:sqref>${sqref}</xm:sqref></x14:dataValidation>`;
    const extended = async (...rules) =>
      patch(await file(rule('A1:A2')), {
        [SHEET]: xml =>
          xml.replace(
            '</worksheet>',
            `<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="${rules.length}">${rules.join('')}</x14:dataValidations></ext></extLst></worksheet>`
          ),
      });

    it('are read and written', async () => {
      const workbook = await load(
        await extended(extension('B2:B3 D1', 'Other!$A$1:$A$3'), extension('C2:C1048576', 'Other!A1', 'whole'))
      );
      const [sheet] = workbook.worksheets;
      expect(sheet.getCell('B3').dataValidation).to.deep.equal({
        type: 'list',
        allowBlank: true,
        showErrorMessage: true,
        formulae: ['Other!$A$1:$A$3'],
      });
      expect(sheet.getCell('C9').dataValidation.formulae).to.deep.equal(['Other!A1']);
      expect((await rulesOf(workbook)).sort()).to.deep.equal([
        ['A1:A2', '"a,b"'],
        ['B2:B3', 'Other!$A$1:$A$3'],
        ['C2:C1048576', 'Other!A1'],
        ['D1', 'Other!$A$1:$A$3'],
      ]);
    });

    it('are left out with ignoreNodes', async () => {
      const workbook = await load(await extended(extension('B2', 'Other!$A$1')), {ignoreNodes: ['dataValidations']});
      expect(workbook.worksheets[0].dataValidations.model).to.deep.equal({});
    });
  });
});
