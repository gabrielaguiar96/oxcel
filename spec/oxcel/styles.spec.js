// Styles and themes that oxcel must not change.
const {check} = require('./package');
const {ExcelJS, load, texts, patch, fileOf, stream, STYLES, STRINGS} = require('./files');

const RELS = 'xl/_rels/workbook.xml.rels';
const TYPES = '[Content_Types].xml';
const THEME = 'xl/theme/theme1.xml';

const again = async buffer => (await load(buffer)).xlsx.writeBuffer();

describe('styles', () => {
  describe('of a font', () => {
    it('are off with val="0" or "false"', async () => {
      const buffer = await patch(
        await fileOf(ws => {
          ws.getCell('A1').value = 'x';
          ws.getCell('A1').font = {bold: true, italic: true, strike: true, outline: true, name: 'Segoe UI', size: 9};
          ws.getCell('B1').value = {richText: [{font: {bold: true, italic: true, size: 9}, text: 'r'}, {font: {bold: true}, text: 's'}]};
        }),
        {
          [STYLES]: xml => xml.replace('<b/>', '<b val="0"/>').replace('<i/>', '<i val="false"/>').replace('<strike/>', '<strike val="1"/>').replace('<outline/>', '<outline val="true"/>'),
          [STRINGS]: xml => xml.replace('<b/>', '<b val="0"/>').replace('<i/>', '<i val="false"/>'),
        }
      );
      const ws = (await load(buffer)).worksheets[0];
      expect(ws.getCell('A1').font).to.deep.equal({strike: true, outline: true, name: 'Segoe UI', size: 9});
      expect(ws.getCell('B1').value.richText.map(({font}) => font)).to.deep.equal([{size: 9}, {bold: true}]);
      const [[row]] = await stream(buffer);
      expect(row.getCell(1).font).to.deep.equal({strike: true, outline: true, name: 'Segoe UI', size: 9});
      expect(row.getCell(2).value.richText.map(({font}) => font)).to.deep.equal([{size: 9}, {bold: true}]);
    });
  });

});
