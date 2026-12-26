// Data validations: large ranges, ranges that make no sense, and formulas.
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
    ...(element.match(/<formula\d>.*?<\/formula\d>/g) || []).map(text => text.replace(/<.*?>/g, '').replace(/&quot;/g, '"')),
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
});
