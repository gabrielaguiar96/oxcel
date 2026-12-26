// Values that a file cannot have, or that changed on their way to a file and back.
const {check} = require('./package');
const {load, texts, patch, fileOf, fileWith, stream, streamOut, SHEET, STRINGS} = require('./files');

const cellOf = (xml, address) => new RegExp(`<c r="${address}".*?(?:</c>|/>)`).exec(xml)[0];

describe('values', () => {
  describe('that are not a number', () => {
    const BAD = {NaN, Infinity, '-Infinity': -Infinity, 'an invalid date': new Date('x')};

    Object.keys(BAD).forEach(name => {
      const value = BAD[name];
      const fill = ws => {
        ws.getCell('A1').value = value;
        ws.getCell('B1').value = 'text';
        ws.getCell('C1').value = {formula: 'A1', result: value};
        ws.getCell('D1').value = {formula: 'A1*2', result: value};
        ws.getCell('D1').note = 'not plain';
        ws.getCell('A1').font = {bold: true};
      };

      it(`${name} is an error in the cell, and the file is good`, async () => {
        for (const buffer of [await fileOf(fill), await streamOut(fill)]) {
          const xml = (await texts(buffer))[SHEET];
          expect(xml).not.to.match(/NaN|Infinity/);
          expect(cellOf(xml, 'A1')).to.match(/ t="e"><v>#NUM!<\/v>/);
          // without a result, Excel finds it
          expect(cellOf(xml, 'C1')).to.match(/<f>A1<\/f><\/c>/);
          const ws = (await load(buffer)).worksheets[0];
          expect(ws.getCell('A1').value).to.deep.equal({error: '#NUM!'});
          expect(ws.getCell('A1').font).to.deep.include({bold: true});
          expect(ws.getCell('B1').value).to.equal('text');
          expect(ws.getCell('C1').value).to.deep.equal({formula: 'A1'});
          expect(ws.getCell('D1').value).to.deep.equal({formula: 'A1*2'});
        }
      });
    });

    it('do not change the shared strings of the other cells', async () => {
      const buffer = await fileOf(ws => {
        for (let i = 0; i < 3000; i++) ws.addRow([`text ${i % 2000}`, i % 7 ? i : NaN, {formula: 'A1', result: NaN}]);
        ws.getCell('D1').value = {richText: [{text: 'rich'}]};
      });
      const ws = (await load(buffer)).worksheets[0];
      for (let i = 0; i < 3000; i++) expect(ws.getCell(i + 1, 1).value).to.equal(`text ${i % 2000}`);
      expect(ws.getCell('D1').value).to.deep.equal({richText: [{text: 'rich'}]});
    });
  });

  describe('of a formula in a cell with a date format', () => {
    const rows =
      '<row r="1"><c r="A1" s="1" t="str"><f>B1</f><v>27/08/2025 19:33:34</v></c><c r="B1" s="1" t="b"><f>1=1</f><v>1</v></c>' +
      '<c r="C1" s="1" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="D1" s="1"><f>E1</f><v>45000</v></c></row>';
    const dated = ws => {
      ws.getCell('A1').value = new Date();
    };

    it('stay a text, a boolean or an error, and only a number is a date', async () => {
      const buffer = await fileWith(rows, {}, dated);
      const ws = (await load(buffer)).worksheets[0];
      const results = 'ABCD'.split('').map(col => ws.getCell(`${col}1`).result);
      expect(results).to.deep.equal(['27/08/2025 19:33:34', true, {error: '#DIV/0!'}, new Date('2023-03-15')]);
      const again = (await load(await ws.workbook.xlsx.writeBuffer())).worksheets[0];
      expect('ABCD'.split('').map(col => again.getCell(`${col}1`).result)).to.deep.equal(results);
    });

    it('is the same with a note or a link in the row', async () => {
      const buffer = await fileWith(rows, {}, (ws, wb) => {
        dated(ws, wb);
        ws.getCell('A1').note = 'n';
      });
      const ws = (await load(buffer)).worksheets[0];
      expect(ws.getCell('A1').result).to.equal('27/08/2025 19:33:34');
      expect(ws.getCell('B1').result).to.equal(true);
      expect(ws.getCell('D1').result).to.deep.equal(new Date('2023-03-15'));
    });
  });

  it('a file with all of them is whole', async () => {
    await check(await fileOf(ws => ws.addRow([NaN, '_x0041_', '\uFFFF', new Date('x')])));
  });
});
