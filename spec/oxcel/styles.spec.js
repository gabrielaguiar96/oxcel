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

  describe('and the theme', () => {
    const withoutTheme = async () =>
      patch(await fileOf(ws => ws.addRow([1])), {
        [THEME]: null,
        [RELS]: xml => xml.replace(/<Relationship [^>]*theme[^>]*>/, ''),
        [TYPES]: xml => xml.replace(/<Override [^>]*theme[^>]*>/, ''),
      });

    it('a file without a theme gives a file that is whole', async () => {
      const buffer = await again(await withoutTheme());
      const {parts} = await check(buffer);
      expect(Object.keys(parts)).to.include(THEME);
      await check(await again(buffer));
    });

    it('clearThemes() gives the theme of a new file', async () => {
      const wb = await load(await fileOf());
      wb.clearThemes();
      expect((await texts(await wb.xlsx.writeBuffer()))[THEME]).to.equal((await texts(await fileOf()))[THEME]);
    });

    it('a theme with another name stays the theme', async () => {
      const mine = (await texts(await fileOf()))[THEME].replace('name="Office Theme"', 'name="Mine"');
      const buffer = await patch(await fileOf(ws => ws.addRow([1])), {
        [THEME]: null,
        'xl/theme/theme7.xml': mine,
        [RELS]: xml => xml.replace('theme1.xml', 'theme7.xml'),
        [TYPES]: xml => xml.replace('theme1.xml', 'theme7.xml'),
      });
      const {parts} = await check(await again(buffer));
      expect(parts[THEME].toString()).to.equal(mine);
      expect(Object.keys(parts)).not.to.include('xl/theme/theme7.xml');
    });

    it('a workbook takes the themes of another', async () => {
      const one = await load(await withoutTheme());
      const two = new ExcelJS.Workbook();
      two.model = one.model;
      await check(await two.xlsx.writeBuffer());
    });
  });
});
