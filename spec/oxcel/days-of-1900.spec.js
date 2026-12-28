// For Excel the day 1 is 1900-01-01, and there is a day 60, 1900-02-29, that never was. A Date of
// ExcelJS is one day less before that. A duration ([h]:mm) has the same numbers, and is no day.
const {ExcelJS, SHEET, load, texts, fileOf, stream, streamOut} = require('./files');
const {patch} = require('./edit-xml');

const utc = text => new Date(`${text}Z`);
const valueIn = (xml, address) => Number(new RegExp(`<c r="${address}"[^>]*>(?:<f>[^<]*</f>)?<v>([^<]*)`).exec(xml)[1]);

// a file with these numbers in the column of each format, and as the result of a formula in the next one
const numbers = (list, formats, edit = () => {}) =>
  fileOf((ws, wb) => {
    edit(wb);
    formats.forEach((numFmt, i) =>
      list.forEach((value, r) => {
        Object.assign(ws.getCell(r + 1, 2 * i + 1), {value, numFmt});
        Object.assign(ws.getCell(r + 1, 2 * i + 2), {value: {formula: 'Z1', result: value}, numFmt});
      })
    );
  });

const DAYS = ['yyyy-mm-dd', 'mm-dd-yy', 'd/m/yyyy h:mm', 'dd.mmm', '[$-416]d "de" mmmm', 'mmm-yy', 'h:mm dd/mm/yy', 'm/d'];
const DURATIONS = ['[h]:mm:ss', 'h:mm', '[mm]:ss', 'd "days" h:mm', 'd h:mm:ss', 'mm:ss.0', '"day" d', 'h:mm:ss d', 'd'];

describe('the first days of 1900', () => {
  const LIST = [0, 0.25, 1, 1.5, 31, 59, 59.75, 61, 62.5, 45000];
  const AS_DAYS = ['1899-12-30', '1899-12-30T06:00', '1900-01-01', '1900-01-01T12:00', '1900-01-31', '1900-02-28', '1900-02-28T18:00', '1900-03-01', '1900-03-02T12:00', '2023-03-15'];
  const AS_DURATIONS = ['1899-12-30', '1899-12-30T06:00', '1899-12-31', '1899-12-31T12:00', '1900-01-30', '1900-02-27', '1900-02-27T18:00', '1900-03-01', '1900-03-02T12:00', '2023-03-15'];
  const dateOf = text => utc(text.includes('T') ? text : `${text}T00:00`);

  [[DAYS, AS_DAYS, 'are what Excel shows'], [DURATIONS, AS_DURATIONS, 'are as before for a duration']].forEach(([formats, expected, name]) =>
    it(name, async () => {
      const buffer = await numbers(LIST, formats);
      const wb = await load(buffer);
      const [ws] = wb.worksheets;
      const [rows] = await stream(buffer);
      formats.forEach((numFmt, i) =>
        LIST.forEach((_, r) => {
          const date = dateOf(expected[r]);
          expect(ws.getCell(r + 1, 2 * i + 1).value, `${numFmt} ${LIST[r]}`).to.deep.equal(date);
          expect(ws.getCell(r + 1, 2 * i + 2).result, `${numFmt} ${LIST[r]}`).to.deep.equal(date);
          expect(rows[r].getCell(2 * i + 1).value, `${numFmt} ${LIST[r]}`).to.deep.equal(date);
        })
      );
      // and back
      const copy = await streamOut(out => {
        ws.eachRow((row, r) => {
          row.eachCell((cell, c) => Object.assign(out.getCell(r, c), {value: cell.value, numFmt: cell.numFmt}));
          out.getRow(r).commit();
        });
      });
      const xmls = [(await texts(await wb.xlsx.writeBuffer()))[SHEET], (await texts(copy))[SHEET]];
      for (const xml of xmls) {
        LIST.forEach((value, r) => {
          for (let col = 1; col <= 2 * formats.length; col++) {
            const {address} = ws.getCell(r + 1, col);
            expect(valueIn(xml, address), address).to.be.closeTo(value, 1e-9);
          }
        });
      }
    })
  );

  it('are the ones that you write, also without a format', async () => {
    const dates = ws => {
      ws.getCell('A1').value = utc('1900-01-01T00:00');
      ws.getCell('B1').value = utc('1900-02-28T06:00');
      ws.getCell('C1').value = utc('1900-03-01T00:00');
      Object.assign(ws.getCell('D1'), {value: utc('1900-01-01T00:00'), numFmt: '[h]:mm'});
      // what ExcelJS gave for the day 1
      ws.getCell('E1').value = utc('1899-12-31T00:00');
    };
    for (const buffer of [await fileOf(dates), await streamOut(dates)]) {
      const xml = (await texts(buffer))[SHEET];
      expect(['A1', 'B1', 'C1', 'D1', 'E1'].map(address => valueIn(xml, address))).to.deep.equal([1, 59.25, 61, 2, 1]);
    }
  });

  it('are the same with the format of the row', async () => {
    const xml = '<sheetData><row r="1" s="1" customFormat="1"><c r="B1"><v>1</v></c><c r="C1"><v>59</v></c></row></sheetData>';
    const file = await fileOf(ws => { ws.getCell('A1').numFmt = 'yyyy-mm-dd'; });
    const buffer = await patch(file, {[SHEET]: old => old.replace(/<sheetData>.*<\/sheetData>/, xml)});
    const [[row]] = await stream(buffer);
    expect([row.getCell(2).value, row.getCell(3).value]).to.deep.equal([utc('1900-01-01T00:00'), utc('1900-02-28T00:00')]);
  });

  it('are other days with date1904', async () => {
    const buffer = await numbers([1, 45000], ['yyyy-mm-dd'], wb => { wb.properties.date1904 = true; });
    const wb = await load(buffer);
    expect(wb.worksheets[0].getCell('A1').value).to.deep.equal(utc('1904-01-02T00:00'));
    expect(valueIn((await texts(await wb.xlsx.writeBuffer()))[SHEET], 'A1')).to.equal(1);
  });

  it('are right in a rule for dates', async () => {
    const buffer = await fileOf(ws => {
      ws.getCell('A1').dataValidation = {type: 'date', operator: 'greaterThan', formulae: [utc('1900-01-01T00:00')]};
    });
    expect((await texts(buffer))[SHEET]).to.contain('<formula1>1</formula1>');
    expect((await load(buffer)).worksheets[0].getCell('A1').dataValidation.formulae).to.deep.equal([utc('1900-01-01T00:00')]);
  });

  it('are right in a rule for dates with date1904', async () => {
    const dates = [utc('1904-01-02T00:00'), utc('1904-03-01T00:00')];
    const buffer = await fileOf((ws, wb) => {
      wb.properties.date1904 = true;
      ws.getCell('A1').dataValidation = {type: 'date', operator: 'between', formulae: dates};
    });
    expect((await texts(buffer))[SHEET]).to.contain('<formula1>1</formula1><formula2>60</formula2>');
    expect((await load(buffer)).worksheets[0].getCell('A1').dataValidation.formulae).to.deep.equal(dates);
  });

  it('keep all the digits of their time', async () => {
    const list = [1, 1.1, 2.3, 7.7, 16.9, 31.933333333333334, 45.123456789, 59.99];
    const wb = await load(await numbers(list, ['yyyy-mm-dd hh:mm']));
    const xml = (await texts(await wb.xlsx.writeBuffer()))[SHEET];
    list.forEach((value, r) => expect(valueIn(xml, `A${r + 1}`), `${value}`).to.be.closeTo(value, 1e-14));
    // hours and minutes are the numbers of Excel
    expect([2, 3, 4, 5].map(r => valueIn(xml, `A${r}`))).to.deep.equal([1.1, 2.3, 7.7, 16.9]);
  });
});

describe('cell.duration', () => {
  const HOUR = 3600000;

  it('is the time in milliseconds, whatever the format is', async () => {
    const formats = ['[h]:mm:ss', 'yyyy-mm-dd h:mm', '0.00'];
    for (const date1904 of [false, true]) {
      const buffer = await numbers([0, 9.5 / 24, 1.5, 100 / 24], formats, wb => { wb.properties.date1904 = date1904; });
      const [ws] = (await load(buffer)).worksheets;
      const [rows] = await stream(buffer);
      for (let col = 1; col <= 6; col++) {
        expect([1, 2, 3, 4].map(row => ws.getCell(row, col).duration), `${col}`).to.deep.equal([0, 9.5 * HOUR, 36 * HOUR, 100 * HOUR]);
        expect(rows.map(row => row.getCell(col).duration), `${col}`).to.deep.equal([0, 9.5 * HOUR, 36 * HOUR, 100 * HOUR]);
      }
    }
  });

  it('is undefined for anything else', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    ws.addRow([null, 'x', true, {formula: 'A1'}, {formula: 'A1', result: 'x'}, {error: '#N/A'}, new Date(NaN)]);
    ws.getRow(1).eachCell({includeEmpty: true}, cell => expect(cell.duration, cell.address).to.equal(undefined));
  });
});
