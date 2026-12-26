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

  describe('of a cell that came from a file', () => {
    const RED = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFF0000'}};
    const FONT = {name: 'Arial', size: 9};
    // without the empty border and fill that a file has
    const styleOf = ({style: {border, fill, ...style}}) => (fill && fill.pattern !== 'none' ? {...style, fill} : style);

    // the cells, rows 5 and 6 and the columns E and F of this file have one style
    const shared = () =>
      fileOf(ws => {
        for (const row of [1, 2]) for (const col of [1, 2, 3]) Object.assign(ws.getCell(row, col), {value: row * col, font: FONT});
        for (const row of [5, 6]) {
          ws.getRow(row).height = 20;
          ws.getRow(row).font = FONT;
        }
        for (const col of [5, 6]) {
          ws.getColumn(col).width = 20;
          ws.getColumn(col).font = FONT;
        }
      });

    it('changes without the others', async () => {
      const wb = await load(await shared());
      const [ws] = wb.worksheets;
      expect(ws.getCell('A1').style).to.equal(ws.getCell('A2').style);
      ws.getCell('A1').fill = RED;
      ws.getCell('B1').fill = RED;
      ws.getCell('C1').numFmt = '0.00';
      ws.getRow(5).fill = RED;
      ws.getColumn(5).fill = RED;
      for (const sheet of [ws, (await load(await wb.xlsx.writeBuffer())).worksheets[0]]) {
        expect(styleOf(sheet.getCell('A1'))).to.deep.equal({font: FONT, fill: RED});
        expect(styleOf(sheet.getCell('B1'))).to.deep.equal({font: FONT, fill: RED});
        expect(styleOf(sheet.getCell('C1'))).to.deep.equal({font: FONT, numFmt: '0.00'});
        for (const address of ['A2', 'B2', 'C2']) expect(styleOf(sheet.getCell(address))).to.deep.equal({font: FONT});
        expect(styleOf(sheet.getRow(5))).to.deep.equal({font: FONT, fill: RED});
        expect(styleOf(sheet.getRow(6))).to.deep.equal({font: FONT});
        expect(styleOf(sheet.getColumn(5))).to.deep.equal({font: FONT, fill: RED});
        expect(styleOf(sheet.getColumn(6))).to.deep.equal({font: FONT});
      }
    });

    it('changes without the others in a stream', async () => {
      const [rows] = await stream(await shared());
      rows[0].getCell(1).fill = RED;
      expect(styleOf(rows[0].getCell(1))).to.deep.equal({font: FONT, fill: RED});
      expect(styleOf(rows[0].getCell(2))).to.deep.equal({font: FONT});
      expect(styleOf(rows[1].getCell(1))).to.deep.equal({font: FONT});
      rows[2].fill = RED;
      expect(styleOf(rows[2])).to.deep.equal({font: FONT, fill: RED});
      expect(styleOf(rows[3])).to.deep.equal({font: FONT});
    });

    it('changes without the others when a row changes, also with the style of a cell', async () => {
      const [ws] = (await load(await shared())).worksheets;
      ws.getRow(5).style = ws.getCell('A1').style;
      ws.getColumn(7).style = ws.getCell('A1').style;
      ws.getRow(1).fill = RED;
      ws.getRow(5).numFmt = '0.00';
      ws.getColumn(7).numFmt = '0.00';
      expect(styleOf(ws.getCell('A1'))).to.deep.equal({font: FONT, fill: RED});
      expect(styleOf(ws.getCell('A2'))).to.deep.equal({font: FONT});
    });

    it('gets what was changed in the style that it shares', async () => {
      const [ws] = (await load(await shared())).worksheets;
      ws.getCell('A1').fill = RED;
      ws.getCell('B1').fill = RED;
      ws.getCell('A2').style.numFmt = '0.00';
      ws.getCell('C1').fill = RED;
      expect(styleOf(ws.getCell('B1'))).to.deep.equal({font: FONT, fill: RED});
      expect(styleOf(ws.getCell('B2'))).to.deep.equal({font: FONT, numFmt: '0.00'});
      expect(styleOf(ws.getCell('C1'))).to.deep.equal({font: FONT, fill: RED, numFmt: '0.00'});
    });
  });

  describe('of a border', () => {
    it('is nothing with style="none"', async () => {
      const buffer = await patch(
        await fileOf(ws => {
          ws.getCell('A1').value = 1;
          ws.getCell('A1').border = {left: {style: 'thin'}, right: {style: 'thin', color: {argb: 'FFFF0000'}}, top: {style: 'thin'}};
        }),
        {[STYLES]: xml => xml.replace('<left style="thin"', '<left style="none"').replace('<right style="thin"', '<right style="none"')}
      );
      const border = {top: {style: 'thin'}};
      const wb = await load(buffer);
      expect(wb.worksheets[0].getCell('A1').border).to.deep.equal(border);
      const [[row]] = await stream(buffer);
      expect(row.getCell(1).border).to.deep.equal(border);
      expect((await load(await wb.xlsx.writeBuffer())).worksheets[0].getCell('A1').border).to.deep.equal(border);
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
