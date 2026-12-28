// Styles and themes that oxcel must not change.
const {check} = require('./package');
const {corpus} = require('./oracle');
const {ExcelJS, load, texts, patch, fileOf, stream, streamOut, SHEET, STYLES, STRINGS} = require('./files');

const RELS = 'xl/_rels/workbook.xml.rels';
const TYPES = '[Content_Types].xml';
const THEME = 'xl/theme/theme1.xml';

const again = async buffer => (await load(buffer)).xlsx.writeBuffer();

describe('styles', () => {
  it('stay apart, also if there are more fills and borders than a usual file has', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('S');
    const color = i => ({argb: `FF${i.toString(16).padStart(6, '0')}`});
    const styleOf = i => ({
      ...(i % 2 && {fill: {type: 'pattern', pattern: 'solid', fgColor: color(i)}}),
      ...(i % 3 && {border: {top: {style: 'thin', color: color(i)}}}),
      ...(i % 5 && {font: {size: 5 + (i % 7), name: 'Arial'}}),
      ...(i % 7 && {numFmt: `0.0"${i % 11}"`}),
      ...(i % 11 === 1 && {alignment: {horizontal: 'center'}}),
    });
    const count = 2600;
    // each one two times
    for (let i = 0; i < 2 * count; i++) {
      sheet.getCell(i + 1, 1).value = i;
      sheet.getCell(i + 1, 1).style = styleOf(i % count);
    }
    const buffer = await workbook.xlsx.writeBuffer();
    const xfs = /<cellXfs count="(\d+)">(.*?)<\/cellXfs>/.exec((await texts(buffer))[STYLES]);
    const all = xfs[2].match(/<xf .*?(?:\/>|<\/xf>)/g);
    expect(new Set(all.map(xf => xf.replace(/<\/xf>$/, ''))).size).to.equal(+xfs[1]);
    const read = (await load(buffer)).getWorksheet('S');
    // a cell of a file has these where the first one had none
    const font = {size: 11, color: {theme: 1}, name: 'Calibri', family: 2, scheme: 'minor'};
    const nothing = {fill: {type: 'pattern', pattern: 'none'}, border: {}, font};
    for (let i = 0; i < 2 * count; i += 13) {
      expect({...nothing, ...read.getCell(i + 1, 1).style}).to.deep.equal({...nothing, ...styleOf(i % count)});
    }
  });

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

    it('is a plain object, as in ExcelJS', async () => {
      const buffer = await shared();
      const [ws] = (await load(buffer)).worksheets;
      const [rows] = await stream(buffer);
      for (const {style} of [ws.getCell('A1'), ws.getRow(5), ws.getColumn(5), rows[0].getCell(1), rows[2]]) {
        expect(style.font).to.deep.equal(FONT);
        expect(Object.getPrototypeOf(style)).to.equal(Object.prototype);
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

  describe('without a font', () => {
    const ARIAL = {size: 9, name: 'Arial', family: 2};
    const FONTS = /<fonts.*?<\/fonts>/;
    const XFS = /<cellXfs.*?<\/cellXfs>/;
    const CALIBRI = '<font><color theme="1"/><family val="2"/><scheme val="minor"/><sz val="11"/><name val="Calibri"/></font>';
    const partOf = async (buffer, pattern, name = STYLES) => pattern.exec((await texts(buffer))[name])[0];

    // a file that another program made, where the cells without a style are Arial 9 in the middle
    const withArial = async () =>
      patch(
        await fileOf(ws => {
          ws.addRow([1, 'a', 2]);
          ws.getCell('B1').font = {bold: true};
          ws.getCell('C1').alignment = {horizontal: 'left'};
        }),
        {
          [STYLES]: xml =>
            xml
              .replace(CALIBRI, '<font><sz val="9"/><name val="Arial"/><family val="2"/></font>')
              .replace(/(<cellXfs[^>]*>)<xf([^>]*)\/>/, '$1<xf$2 applyAlignment="1"><alignment vertical="center"/></xf>'),
        }
      );

    it('keep the default font of their file', async () => {
      const buffer = await withArial();
      const wb = await load(buffer);
      expect(wb.defaultFont).to.deep.equal(ARIAL);
      const copy = new ExcelJS.Workbook();
      copy.model = wb.model;
      for (const book of [wb, copy]) {
        const written = await book.xlsx.writeBuffer();
        await check(written);
        expect(await partOf(written, FONTS)).to.contain('<fonts count="2" x14ac:knownFonts="1"><font><family val="2"/><sz val="9"/><name val="Arial"/></font>');
        const xfs = (await partOf(written, XFS)).split('<xf ').slice(1);
        expect(xfs[0]).to.contain('fontId="0"').and.to.contain('<alignment vertical="center"/>');
        expect(xfs[1]).to.contain('fontId="1"').and.not.to.contain('<alignment');
        expect(xfs[2]).to.contain('fontId="0"').and.to.contain('<alignment horizontal="left"/>');
        expect(await partOf(written, /<c r="A1"[^>]*>/, SHEET)).to.equal('<c r="A1">');
      }
    });

    it('have a format for dates in a file that has one for all cells', async () => {
      const wb = await load(await withArial());
      wb.worksheets[0].getCell('D1').value = new Date(Date.UTC(2020, 0, 1));
      const [, , , xf] = (await partOf(await wb.xlsx.writeBuffer(), XFS)).split('<xf ').slice(1);
      expect(xf).to.contain('numFmtId="14"').and.to.contain('<alignment vertical="center"/>');
    });

    it('have the default font of a new workbook', async () => {
      const wb = new ExcelJS.Workbook();
      expect(wb.defaultFont).to.equal(undefined);
      wb.addWorksheet('S').addRow(['x', new Date(0)]);
      expect(await partOf(await wb.xlsx.writeBuffer(), FONTS)).to.contain(`<fonts count="1" x14ac:knownFonts="1">${CALIBRI}`);
      wb.defaultFont = {name: 'Arial', size: 9};
      for (const options of [{}, {useStyles: false}]) {
        const buffer = await wb.xlsx.writeBuffer(options);
        await check(buffer);
        expect((await load(buffer)).defaultFont).to.deep.equal({size: 9, name: 'Arial', color: {theme: 1}});
      }
      wb.defaultFont = {size: 20};
      expect((await load(await wb.xlsx.writeBuffer())).defaultFont).to.deep.equal({size: 20, name: 'Calibri', family: 2, scheme: 'minor', color: {theme: 1}});
    });

    it('tell the font that Excel shows', async () => {
      const calibri = {size: 11, color: {theme: 1}, name: 'Calibri', family: 2, scheme: 'minor'};
      const wb = new ExcelJS.Workbook();
      const cell = wb.addWorksheet('S').getCell('A1');
      expect(cell.effectiveFont).to.deep.equal(calibri);
      wb.defaultFont = {name: 'Arial', size: 9};
      expect(cell.effectiveFont).to.deep.equal({size: 9, name: 'Arial', color: {theme: 1}});
      expect(cell.font).to.equal(undefined);
      expect(cell.style).to.deep.equal({});

      const buffer = await withArial();
      const [[row]] = await stream(buffer);
      for (const cells of [row, (await load(buffer)).worksheets[0].getRow(1)]) {
        const [a, b] = [cells.getCell('A'), cells.getCell('B')];
        expect(a.font).to.equal(undefined);
        expect(a.effectiveFont).to.deep.equal(ARIAL);
        expect(b.effectiveFont).to.deep.equal(b.font).and.to.deep.equal({bold: true});
        b.effectiveFont.bold = false;
        expect(b.font).to.deep.equal({bold: true});
      }
      // the styles are not read, so nobody knows
      const [[plain]] = await stream(buffer, {styles: 'ignore'});
      expect(plain.getCell('A').effectiveFont).to.deep.equal({});
    });

    it('have the default font of a stream', async () => {
      const font = {name: 'Arial', size: 9};
      const edit = ws => {
        ws.addRow(['x']).commit();
        const row = ws.addRow(['y']);
        row.font = {bold: true};
        row.commit();
      };
      const files = [
        await streamOut(edit, {defaultFont: font}),
        await streamOut((ws, wb) => {
          wb.defaultFont = font;
          edit(ws);
        }),
        await streamOut(edit, {defaultFont: font, useStyles: false}),
      ];
      for (const buffer of files) {
        await check(buffer);
        expect((await load(buffer)).defaultFont).to.deep.equal({...font, color: {theme: 1}});
      }
      expect((await load(files[0])).worksheets[0].getCell('A2').font).to.deep.equal({bold: true});
    });
  });

  describe('with a name', () => {
    const RED = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFF0000'}};
    const XFS = /<cellStyleXfs.*?<\/cellStyleXfs>/;
    const NAMES = /<cellStyles.*?<\/cellStyles>/;
    // `Mine` gives its fill to the cells, that do not have it themselves
    const named = async () =>
      patch(
        await fileOf(ws => {
          ws.addRow([1, 2, 3]);
          ws.addRow([4]);
          ws.getCell('A1').fill = RED;
          ws.getCell('B1').numFmt = '0.00';
          ws.getRow(3).height = 30;
          ws.getRow(3).numFmt = '0.00';
          ws.getColumn(5).width = 20;
          ws.getColumn(5).numFmt = '0.00';
        }),
        {
          [STYLES]: xml =>
            xml
              .replace(XFS, '<cellStyleXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" applyFont="0" applyFill="0" applyBorder="0" applyAlignment="0" applyProtection="0"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" applyNumberFormat="0"><alignment vertical="top"/></xf></cellStyleXfs>')
              .replace(/fillId="2" borderId="0" xfId="0" applyFill="1"/, 'fillId="0" borderId="0" xfId="2"')
              .replace(/(<xf numFmtId="2"[^>]*)xfId="0"/, '$1xfId="2" applyFill="0"')
              .replace(NAMES, '<cellStyles count="3"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Percent" xfId="1" builtinId="5" customBuiltin="1"/><cellStyle name="Mine &amp; yours" xfId="2"/></cellStyles>'),
        }
      );
    const xfOf = (all, cell) => {
      const [, style] = new RegExp(`${cell}[^>]* s(?:tyle)?="(\\d+)"`).exec(all[SHEET]);
      return /<cellXfs.*?<\/cellXfs>/.exec(all[STYLES])[0].split('<xf ')[+style + 1];
    };

    it('stay in the file', async () => {
      const wb = await load(await named());
      const copy = new ExcelJS.Workbook();
      copy.model = wb.model;
      for (const book of [wb, copy]) {
        const buffer = await book.xlsx.writeBuffer();
        await check(buffer);
        const all = await texts(buffer);
        const styles = XFS.exec(all[STYLES])[0].split('<xf ');
        expect(styles).to.have.length(4);
        expect(styles[2]).to.contain('numFmtId="9"').and.to.contain('applyFont="0" applyFill="0" applyBorder="0" applyAlignment="0" applyProtection="0"/>');
        expect(styles[2]).not.to.contain('applyNumberFormat');
        expect(styles[3]).to.contain('applyNumberFormat="0"').and.to.contain('<alignment vertical="top"/>');
        const fill = /fillId="(\d+)"/.exec(styles[3])[1];
        expect(/<fills.*<\/fills>/.exec(all[STYLES])[0].split('<fill>')[+fill + 1]).to.contain('FFFF0000');
        expect(NAMES.exec(all[STYLES])[0]).to.equal(NAMES.exec((await texts(await named()))[STYLES])[0]);
        expect(xfOf(all, '<c r="A1"')).to.contain('fillId="0"').and.to.contain('xfId="2"').and.not.to.contain('applyFill');
        for (const cell of ['<c r="B1"', '<row r="3"', '<col min="5"']) {
          expect(xfOf(all, cell), cell).to.contain('numFmtId="2"').and.to.contain('xfId="2"').and.to.contain('applyFill="0"');
        }
      }
    });

    corpus().forEach(({name, buffer}) => {
      it(`stay in ${name}`, async () => {
        let wb;
        let written;
        try {
          wb = await load(buffer);
          written = await wb.xlsx.writeBuffer();
        } catch (error) {
          return; // not a file for this test
        }
        const {NAMED} = require('../../lib/doc/cell');
        // the name and the look of each cell
        const looks = book => {
          const {names, xfs} = book._fileStyles;
          const found = {font: book.defaultFont, names: names.map(({name: own, xfId}) => [own, xfs[xfId].parts])};
          book.eachSheet(ws =>
            ws.eachRow(row =>
              row.eachCell(({address, style}) => {
                const {xf, apply} = style[NAMED] || {};
                if (!xf) return;
                const at = names.find(({xfId}) => xfs[xfId] === xf);
                found[`${ws.name}!${address}`] = [at && at.name, apply, style];
              })
            )
          );
          // what says nothing is not written, and one underline is written without a name
          return JSON.parse(JSON.stringify(found), (key, value) => {
            if (key === 'underline') return value === true ? 'single' : value;
            if (key === 'alignment') return Object.fromEntries(Object.entries(value).filter(([, is]) => is && is !== 'general'));
            if (key === 'numFmt' && value === 'General') return undefined;
            return ['left', 'right', 'top', 'bottom', 'diagonal'].includes(key) && value.color && !value.style ? undefined : value;
          });
        };
        if (wb._fileStyles.names.length) expect(looks(await load(written))).to.deep.equal(looks(wb));
      });
    });

    it('have their number formats in a file without cells', async () => {
      const buffer = await patch(await fileOf(), {
        [STYLES]: xml =>
          xml
            .replace('<fonts', '<numFmts count="2"><numFmt numFmtId="170" formatCode="0.000&quot;x&quot;"/><numFmt numFmtId="171" formatCode="0.0000"/></numFmts><fonts')
            .replace(XFS, '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
            .replace(/(<cellXfs[^>]*><xf )numFmtId="0"/, '$1numFmtId="171"')
            .replace(NAMES, '<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Mine" xfId="1"/></cellStyles>'),
      });
      const all = (await texts(await again(buffer)))[STYLES];
      const formats = [...all.matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map(([, id, code]) => [id, code]);
      expect(formats.map(([, code]) => code)).to.have.members(['0.000&quot;x&quot;', '0.0000']);
      const used = [...all.matchAll(/<xf numFmtId="(\d+)"/g)].map(([, id]) => id).filter(id => id !== '0');
      expect(used).to.have.members(formats.map(([id]) => id));
    });

    it('may be without a name, or say something wrong', async () => {
      const wrong = '<cellStyles count="3"><cellStyle name="a" xfId="length"/><cellStyle name="b" xfId="9"/><cellStyle name="c"/></cellStyles>';
      for (const names of ['', wrong]) {
        const buffer = await patch(await named(), {[STYLES]: xml => xml.replace(NAMES, names)});
        const written = await again(buffer);
        await check(written);
        const all = await texts(written);
        expect(NAMES.exec(all[STYLES])[0]).to.contain('<cellStyles count="1"><cellStyle name="Normal"');
        expect(XFS.exec(all[STYLES])[0].split('<xf ')).to.have.length(4);
        expect(xfOf(all, '<c r="A1"')).to.contain('xfId="2"');
      }
    });

    it('stay when the cell changes', async () => {
      const wb = await load(await named());
      const [ws] = wb.worksheets;
      ws.getCell('A1').font = {bold: true};
      ws.getCell('B1').fill = {type: 'pattern', pattern: 'none'};
      ws.getCell('C1').style = {...ws.getCell('A1').style};
      ws.getCell('A2').style = {font: {bold: true}};
      const all = await texts(await wb.xlsx.writeBuffer());
      expect(xfOf(all, '<c r="A1"')).to.contain('xfId="2"').and.to.contain('applyFont="1"').and.not.to.contain('applyFill');
      expect(xfOf(all, '<c r="B1"')).to.contain('fillId="0"').and.to.contain('xfId="2"').and.to.contain('applyFill="1"');
      expect(xfOf(all, '<c r="C1"')).to.equal(xfOf(all, '<c r="A1"'));
      expect(xfOf(all, '<c r="A2"')).to.contain('xfId="0"').and.to.contain('applyFont="1"');
    });

    it('stay with `ownStyles` when somebody reads or copies them, and not when they change', async () => {
      const buffer = await named();
      const before = (await texts(await again(buffer)))[STYLES];
      const wb = new ExcelJS.Workbook();
      wb.ownStyles = true;
      await wb.xlsx.load(buffer);
      const [ws] = wb.worksheets;
      const read = () => {
        ws.eachRow(row => row.eachCell(cell => [cell.font, cell.fill, cell.border]));
        for (const line of [ws.getRow(3), ws.getColumn(5)]) expect([line.font, line.fill, line.border]).to.have.length(3);
      };
      read();
      ws.getCell('A1').style = {...ws.getCell('A1').style};
      expect((await texts(await wb.xlsx.writeBuffer()))[STYLES]).to.equal(before);
      ws.mergeCells('B1:C1');
      read();
      const {[STYLES]: merged, ...others} = await texts(await wb.xlsx.writeBuffer());
      expect(merged.replace(/<cellXfs.*/, '')).to.equal(before.replace(/<cellXfs.*/, ''));
      expect(xfOf({[STYLES]: merged, ...others}, '<c r="B1"')).to.not.contain('applyFont="1"');
      ws.getCell('B1').font.bold = true;
      expect(xfOf(await texts(await wb.xlsx.writeBuffer()), '<c r="C1"')).to.contain('applyFont="1"');
    });

    it('are left out in another workbook', async () => {
      const wb = await load(await named());
      const other = new ExcelJS.Workbook();
      other.addWorksheet('S').getCell('A1').style = wb.worksheets[0].getCell('B1').style;
      const buffer = await other.xlsx.writeBuffer();
      await check(buffer);
      expect(xfOf(await texts(buffer), '<c r="A1"')).to.contain('numFmtId="2"').and.to.contain('xfId="0"');
    });
  });

  // the xf of the first element that starts with `start`
  const styleIn = (all, start) => {
    const id = Number((new RegExp(`${start}[^>]* s="(\\d+)"`).exec(all[SHEET]) || [])[1] || 0);
    return /<cellXfs.*<\/cellXfs>/.exec(all[STYLES])[0].split('<xf ')[id + 1];
  };

  describe('with an apostrophe before the text', () => {
    // A1, row 3 and column E
    const quoted = async () =>
      patch(
        await fileOf(ws => {
          ws.addRow(['007', '008']);
          ws.getCell('A1').numFmt = '@';
          ws.getCell('B1').numFmt = '0.00';
          ws.getRow(3).height = 30;
          ws.getRow(3).numFmt = '@';
          ws.getColumn(5).width = 20;
          ws.getColumn(5).numFmt = '@';
        }),
        {[STYLES]: xml => xml.replace('<xf numFmtId="49"', '<xf quotePrefix="1" numFmtId="49"')}
      );
    const PLACES = ['<c r="A1"', '<row r="3"'];

    it('keep it', async () => {
      const wb = await load(await quoted());
      const [ws] = wb.worksheets;
      for (const {style} of [ws.getCell('A1'), ws.getRow(3), ws.getColumn(5)]) expect(style.quotePrefix).to.equal(true);
      expect(ws.getCell('B1').style).to.not.have.property('quotePrefix');
      ws.getCell('A1').font = {bold: true};
      const buffer = await wb.xlsx.writeBuffer();
      await check(buffer);
      const all = await texts(buffer);
      for (const place of PLACES) expect(styleIn(all, place)).to.contain('quotePrefix="1"').and.to.contain('numFmtId="49"');
      expect(styleIn(all, '<c r="B1"')).to.not.contain('quotePrefix');
      expect((await load(buffer)).worksheets[0].getColumn(5).quotePrefix).to.equal(true);
    });

    it('keep it in a stream', async () => {
      const [rows] = await stream(await quoted());
      expect(rows[0].getCell(1).quotePrefix).to.equal(true);
      expect(rows[1].quotePrefix).to.equal(true);
      const all = await texts(
        await streamOut(ws => {
          const row = ws.addRow(['007', '008']);
          row.getCell(1).style = rows[0].getCell(1).style;
          row.commit();
        })
      );
      expect(styleIn(all, '<c r="A1"')).to.contain('quotePrefix="1"');
      expect(all[STYLES].split('quotePrefix')).to.have.length(2);
    });

    it('get it and lose it like any other part of a style', async () => {
      const wb = await load(await quoted());
      const [ws] = wb.worksheets;
      ws.getCell('A1').quotePrefix = false;
      ws.getCell('B1').quotePrefix = true;
      ws.getRow(5).quotePrefix = true;
      ws.getCell('B5').value = '009';
      ws.getColumn(7).quotePrefix = true;
      ws.getCell('G6').value = '010';
      const all = await texts(await wb.xlsx.writeBuffer());
      expect(styleIn(all, '<c r="A1"')).to.not.contain('quotePrefix');
      expect(styleIn(all, '<c r="B1"')).to.contain('quotePrefix="1"').and.to.contain('numFmtId="2"');
      for (const place of ['<c r="B5"', '<c r="G6"', '<row r="3"']) expect(styleIn(all, place)).to.contain('quotePrefix="1"');
    });
  });

  it('keep a last line that is justified', async () => {
    const alignment = {horizontal: 'distributed', justifyLastLine: true};
    const buffer = await patch(await fileOf(ws => Object.assign(ws.getCell('A1'), {value: 'x y', alignment: {horizontal: 'distributed'}})), {
      [STYLES]: xml => xml.replace('<alignment ', '<alignment justifyLastLine="1" '),
    });
    const wb = await load(buffer);
    expect(wb.worksheets[0].getCell('A1').alignment).to.deep.equal(alignment);
    expect((await stream(buffer))[0][0].getCell(1).alignment).to.deep.equal(alignment);
    const written = await wb.xlsx.writeBuffer();
    await check(written);
    expect((await texts(written))[STYLES]).to.contain('<alignment horizontal="distributed" justifyLastLine="1"/>');
    const off = await patch(buffer, {[STYLES]: xml => xml.replace('justifyLastLine="1"', 'justifyLastLine="0"')});
    expect((await load(off)).worksheets[0].getCell('A1').alignment).to.deep.equal({horizontal: 'distributed'});
  });

  it('of a row without cells stay', async () => {
    const FILL = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFF0000'}};
    const buffer = await patch(
      await fileOf(ws => {
        ws.addRow(['x']);
        ws.getCell('B1').fill = FILL;
      }),
      {[SHEET]: xml => xml.replace('</sheetData>', `<row r="20" customFormat="1" s="${/r="B1" s="(\d+)"/.exec(xml)[1]}"/><row r="21"/></sheetData>`)}
    );
    const copy = await load(buffer);
    const sheet = copy.addWorksheet('Copy');
    sheet.model = {...copy.worksheets[0].model, id: sheet.id, name: 'Copy'};
    expect(sheet.findRow(20).fill).to.deep.equal(FILL);

    const wb = await load(buffer);
    const [ws] = wb.worksheets;
    expect(ws.findRow(20).fill).to.deep.equal(FILL);
    ws.getRow(30).font = {bold: true};
    const streamed = await streamOut(out => {
      out.addRow(['x']).commit();
      const row = out.getRow(20);
      row.fill = FILL;
      row.commit();
      out.getRow(30).font = {bold: true};
      out.getRow(30).commit();
    });
    const written = await wb.xlsx.writeBuffer();
    for (const file of [written, streamed]) {
      await check(file);
      const all = await texts(file);
      expect(all[SHEET].match(/<row r="\d+"/g)).to.deep.equal(['<row r="1"', '<row r="20"', '<row r="30"']);
      const [read] = (await load(file)).worksheets;
      expect(read.getRow(20).fill).to.deep.equal(FILL);
      expect(read.getRow(30).font).to.deep.equal({bold: true});
      expect(read.getCell('C20').fill).to.deep.equal(FILL);
      expect(read.actualRowCount).to.equal(1);
    }
  });

  // the rows of a file that have the same styles share one list of them
  describe('of the rows of a file', () => {
    const [BOLD, RED] = [{bold: true}, {color: {argb: 'FFFF0000'}}];
    const FORMAT = '0.00';
    // rows 1 to 4 are the same, 5 has a cell more, and 6 has other styles
    const book = async () => {
      const buffer = await fileOf(ws => {
        for (let r = 1; r <= 6; r++) {
          ws.addRow(r === 5 ? [r, r, r, r] : [r, r, r]);
          ws.getCell(r, 1).font = r === 6 ? RED : BOLD;
          ws.getCell(r, 3).numFmt = FORMAT;
        }
        ws.getCell('D5').font = RED;
      });
      return load(buffer);
    };
    // for each cell: bold, red, number format or nothing
    const letterOf = ({font, numFmt}) => {
      if (font && font.bold) return 'b';
      if (font && font.color && font.color.argb === RED.color.argb) return 'r';
      return numFmt === FORMAT ? 'n' : '-';
    };
    const stylesOf = ws => {
      const all = [];
      ws.eachRow(row => all.push([1, 2, 3, 4].map(c => letterOf(row.getCell(c))).join('')));
      return all;
    };
    const [USUAL, LONG, OTHER] = ['b-n-', 'b-nr', 'r-n-'];
    // the change comes before anybody asks for a cell, and also after a file was written with it
    const changed = async change => {
      const wb = await book();
      const ws = wb.worksheets[0];
      for (let r = 1; r <= 6; r++) ws.getRow(r);
      change(ws);
      const saved = await load(await wb.xlsx.writeBuffer());
      const all = stylesOf(ws);
      expect(stylesOf(saved.worksheets[0])).to.deep.equal(all);
      return all;
    };

    it('are the ones of each row', async () => {
      expect(await changed(() => {})).to.deep.equal([USUAL, USUAL, USUAL, USUAL, LONG, OTHER]);
    });

    it('stay when a row gets another style', async () => {
      const all = await changed(ws => {
        ws.getRow(2).font = RED;
      });
      expect(all).to.deep.equal([USUAL, 'rrrr', USUAL, USUAL, LONG, OTHER]);
    });

    it('stay when a cell gets another style, or a row a new cell', async () => {
      const all = await changed(ws => {
        ws.getCell('B2').font = RED;
        ws.getRow(3).getCell(4).value = 1;
        ws.getRow(4).values = [1, 2];
      });
      expect(all).to.deep.equal([USUAL, 'brn-', USUAL, '----', LONG, OTHER]);
    });

    it('stay when the cells of a row move', async () => {
      const all = await changed(ws => ws.getRow(2).splice(1, 1));
      expect(all).to.deep.equal([USUAL, '-n--', USUAL, USUAL, LONG, OTHER]);
    });

    it('stay when the rows move', async () => {
      const all = await changed(ws => {
        ws.spliceRows(2, 1);
        ws.getRow(2).font = RED;
      });
      expect(all).to.deep.equal([USUAL, 'rrrr', USUAL, LONG, OTHER]);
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
