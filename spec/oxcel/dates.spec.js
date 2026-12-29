// Dates in files, and the number formats that make a date of a number
const {expect} = require('chai');
const {BOOK, STYLES, load, texts, patch, fileOf, fileWith, stream} = require('./files');

const utils = verquire('utils/utils');

const utc = text => new Date(`${text}Z`);

// a file whose cells A1, A2... have one of these formats each: {numFmtId, formatCode?}
const withFormats = (formats, value = 45000) =>
  fileWith(formats.map((_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${i + 1}"><v>${value}</v></c></row>`).join(''), {
    [STYLES]: xml => {
      const custom = formats.filter(({formatCode}) => formatCode);
      const escape = text => text.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
      return xml
        .replace(/<numFmts.*<\/numFmts>/, '')
        .replace(
          '<fonts',
          () =>
            `<numFmts count="${custom.length}">${custom
              .map(({numFmtId, formatCode}) => `<numFmt numFmtId="${numFmtId}" formatCode="${escape(formatCode)}"/>`)
              .join('')}</numFmts><fonts`
        )
        .replace(
          /<cellXfs.*<\/cellXfs>/,
          () =>
            `<cellXfs count="${formats.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>${formats
              .map(({numFmtId}) => `<xf numFmtId="${numFmtId}" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>`)
              .join('')}</cellXfs>`
        );
    },
  });

// numFmt and value of A1, A2..., the same for `load` and WorkbookReader
const cellsOf = async (file, count) => {
  const ws = (await load(file)).worksheets[0];
  const [rows] = await stream(file);
  return Array.from({length: count}, (_, i) => {
    const {numFmt, value} = ws.getCell(i + 1, 1);
    const streamed = rows[i].getCell(1);
    expect([streamed.numFmt, streamed.value]).to.deep.equal([numFmt, value]);
    return [numFmt, value];
  });
};

describe('Dates and number formats', () => {
  it('reads a cell without a style as a date, if the first style is one', async () => {
    const cells = '<row r="1"><c r="A1"><v>45000</v></c><c r="B1" s="0"><v>45000</v></c></row>';
    const file = await fileWith(cells, {
      [STYLES]: xml => xml.replace(/<cellXfs.*<\/cellXfs>/, '<cellXfs count="1"><xf numFmtId="14" fontId="0" fillId="0" borderId="0"/></cellXfs>'),
    });
    const date = utils.excelToDate(45000);
    const [one, two] = await cellsOf(file, 1).then(async ([[, value]]) => [value, (await load(file)).worksheets[0].getCell('B1').value]);
    expect([one, two]).to.deep.equal([date, date]);
  });

  describe('the character after a \\ in a number format', () => {
    const CODES = {
      // the ones that mean something keep the \
      '0.00\\ \\m': '0.00 \\m',
      '#,##0\\d;\\s0': '#,##0\\d;\\s0',
      '0\\.0\\,0': '0\\.0\\,0',
      '0\\"\\0\\#\\%\\@\\;\\\\': '0\\"\\0\\#\\%\\@\\;\\\\',
      '"a\\d"0': '"a\\d"0',
      '#,##0.00\\ [$\\h-1]': '#,##0.00 [$\\h-1]',
      // and the others do not, as before
      'dd\\/mm\\/yyyy': 'dd/mm/yyyy',
      'dd\\.mm\\.yyyy': 'dd.mm.yyyy',
      'yyyy\\-mm\\-dd\\ hh\\:mm': 'yyyy-mm-dd hh:mm',
      'yyyy\\-mm\\-dd\\Thh:mm': 'yyyy-mm-dd\\Thh:mm',
      'mmm\\,\\ yyyy': 'mmm, yyyy',
      '#,##0_);\\(#,##0\\)': '#,##0_);(#,##0)',
    };
    const DATES = 6; // the first ones are numbers

    it('is not lost, and does not make a date of a number', async () => {
      const codes = Object.keys(CODES);
      const file = await withFormats(codes.map((formatCode, i) => ({numFmtId: 164 + i, formatCode})));
      const cells = await cellsOf(file, codes.length);
      const date = utils.excelToDate(45000);
      codes.forEach((code, i) => {
        const isDate = i >= DATES && !code.includes('#');
        expect(cells[i]).to.deep.equal([CODES[code], isDate ? date : 45000]);
      });
      // and goes back to a file
      const written = await (await load(file)).xlsx.writeBuffer();
      expect(await cellsOf(written, codes.length)).to.deep.equal(cells);
    });
  });

  it('knows a date by the parts of the format that are not a text', () => {
    ['yyyy', 'h:mm', '[h]:mm', '0;d', '_d0;m', '[$-411]ge.m.d', '"x"d', '\\dd', 'mm:ss.0', 'yyyy"', 'd\\"m\\"'].forEach(code =>
      expect(utils.isDateFmt(code), code).to.equal(true)
    );
    ['0\\d', '\\m0\\s', '0_d', '*d0', '0 "days"', '"d', '[Red]0', '0.0"\\"', '0\\', '@', '0[$d', '\\"0"m"'].forEach(code =>
      expect(utils.isDateFmt(code), code).to.equal(false)
    );
    const start = Date.now();
    ['\\', '"', '[', '_', '*', '"a', '[a', '\\"'].forEach(part => utils.isDateFmt(part.repeat(1e5)));
    expect(Date.now() - start).to.be.below(500);
  });

  it('reads the number formats that Excel has for some languages', async () => {
    const ids = [14, 27, 30, 31, 32, 34, 50, 55, 58, 59, 62, 70, 81];
    const file = await withFormats(ids.map(numFmtId => ({numFmtId})));
    const date = utils.excelToDate(45000);
    const expected = [
      ['mm-dd-yy', date],
      ['yyyy"年"m"月"', date],
      ['m-d-yy', date],
      ['yyyy"年"m"月"d"日"', date],
      ['h"时"mm"分"', date],
      ['AM/PM h"时"mm"分"', date],
      ['yyyy"年"m"月"', date],
      ['AM/PM h"时"mm"分"', date],
      ['m"月"d"日"', date],
      ['0', 45000],
      ['#,##0.00', 45000],
      ['# ??/??', 45000],
      ['d/m/bb', date],
    ];
    expect(await cellsOf(file, ids.length)).to.deep.equal(expected);
    const written = await (await load(file)).xlsx.writeBuffer();
    expect(await cellsOf(written, ids.length)).to.deep.equal(expected);
  });

  describe('as text (ISO 8601), of a file in the strict format', () => {
    const VALUES = {
      '2024-02-09': utc('2024-02-09T00:00'),
      '2024-02-09T10:20:30': utc('2024-02-09T10:20:30'),
      '2024-02-09T10:20:30.250Z': utc('2024-02-09T10:20:30.250'),
      '2024-02-09T10:20': utc('2024-02-09T10:20'),
      '2024-02-09T10:20:30+02:00': utc('2024-02-09T08:20:30'),
      '10:20:30': utc('1899-12-30T10:20:30'),
      '45000.5': utc('2023-03-15T12:00:00'),
      '2024-13-45': '2024-13-45',
      tomorrow: 'tomorrow',
    };
    const list = Object.keys(VALUES);
    const makeFile = changes => {
      const rows = list.map((text, i) => {
        const r = i + 1;
        const f = '<f>TODAY()</f>';
        return `<row r="${r}"><c r="A${r}" s="1" t="d"><v>${text}</v></c><c r="B${r}" s="1" t="d">${f}<v>${text}</v></c><c r="C${r}" t="d"><v>${text}</v></c></row>`;
      });
      return fileWith(rows.join(''), changes, ws => ws.addRow([new Date(0)]));
    };

    it('reads dates, times and the results of formulas', async () => {
      const file = await makeFile();
      const ws = (await load(file)).worksheets[0];
      const [rows] = await stream(file);
      list.forEach((text, i) => {
        [ws.getRow(i + 1), rows[i]].forEach(row => {
          expect(row.getCell(1).value, text).to.deep.equal(VALUES[text]);
          expect(row.getCell(2).value, text).to.deep.equal({formula: 'TODAY()', result: VALUES[text]});
        });
      });
      // without a format for dates, a time is a number
      expect(ws.getCell('C1').value).to.deep.equal(VALUES['2024-02-09']);
      expect(ws.getCell('C6').value).to.be.closeTo(0.4309, 0.0001);
      expect(rows[5].getCell(3).value).to.equal(ws.getCell('C6').value);
    });

    it('gives the same dates in a file that counts from 1904, and writes them', async () => {
      const file = await makeFile({[BOOK]: xml => xml.replace('<workbookPr', '<workbookPr date1904="1"')});
      const wb = await load(file);
      const again = await load(await wb.xlsx.writeBuffer());
      [wb, again].forEach(({worksheets: [ws]}) => {
        list.slice(0, 5).forEach((text, i) => {
          expect(ws.getCell(i + 1, 1).value, text).to.deep.equal(VALUES[text]);
        });
      });
    });
  });

  it('leaves an invalid date out of the properties of a file', async () => {
    const file = await fileOf((ws, wb) => {
      ws.addRow([1]);
      wb.creator = 'Somebody';
      wb.created = new Date('nothing');
      wb.modified = new Date('2024-01-02T03:04:05Z');
      wb.lastPrinted = new Date(NaN);
    });
    const core = (await texts(file))['docProps/core.xml'];
    expect(core).to.not.match(/dcterms:created|lastPrinted/);
    const wb = await load(file);
    expect(wb.creator).to.equal('Somebody');
    expect(wb.modified).to.deep.equal(new Date('2024-01-02T03:04:05Z'));

    // one that came from a file
    const bad = await patch(file, {
      'docProps/core.xml': xml => xml.replace('<dcterms:modified', '<cp:lastPrinted>?</cp:lastPrinted><dcterms:modified'),
    });
    expect(await texts(await (await load(bad)).xlsx.writeBuffer())).to.have.property('docProps/core.xml');
  });

  it('writes an hour without a date as Excel has it', () => {
    for (const date1904 of [false, true]) {
      for (let second = 0; second < 86400; second += 7) {
        for (const day of [0, 1, 60, 9999]) {
          const value = day + second / 86400;
          const same = utils.dateToExcel(utils.excelToDate(value, date1904), date1904);
          if (same.toPrecision(15) !== value.toPrecision(15)) expect(same).to.equal(value);
        }
      }
    }
    expect(utils.dateToExcel(utils.excelToDate(1344 / 1440))).to.equal(1344 / 1440);
  });
});
