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

});
