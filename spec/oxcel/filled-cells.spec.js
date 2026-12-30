// The cells that the formula of another cell fills. If a text there is a shared string or has fonts, Excel shows
// #VALUE! until it calculates the sheet. Seen in Excel for Mac 16.118, with `calcMode="manual"`
const {PassThrough} = require('stream');
const ExcelJS = require('../../excel');
const {parts: partsOf} = require('./oracle');

const cellsOf = xml => {
  const cells = {};
  for (const [all, address] of xml.matchAll(/<c r="([A-Z]+\d+)"(?:[^>]*\/>|.*?<\/c>)/gs)) cells[address] = all;
  return cells;
};
const isShared = cell => / t="s"/.test(cell);
const textIn = cell => {
  const [, text] = / t="str"[^>]*>(?:<f.*?<\/f>|<f[^>]*\/>)?<v>([^<]*)<\/v><\/c>$/.exec(cell) || [];
  return text;
};
const contentOf = async (buffer, sheet = 1) => {
  const parts = await partsOf(buffer);
  return {
    cells: cellsOf(parts[`xl/worksheets/sheet${sheet}.xml`].toString()),
    strings: (parts['xl/sharedStrings.xml'] || '').toString(),
  };
};

const RICH = {richText: [{font: {bold: true}, text: 'ban'}, {text: 'ana'}]};
const array = (ref, more) => ({formula: 'TRANSPOSE(A1:A3)', shareType: 'array', ref, result: 'apple', ...more});
// the formula is in C2, and its range has C2:E3
const fill = (ws, formula) => {
  ws.getCell('A1').value = 'apple';
  ws.getCell('C1').value = 'above';
  ws.getCell('B2').value = 'left';
  ws.getCell('C2').value = formula;
  ws.getCell('D2').value = 'kiwi';
  ws.getCell('E2').value = 5;
  ws.getCell('F2').value = 'right';
  ws.getCell('B3').value = 'left';
  ws.getCell('C3').value = RICH;
  ws.getCell('D3').value = {text: 'a link', hyperlink: 'https://example.com/'};
  ws.getCell('E3').value = 'a note';
  ws.getCell('E3').note = 'see';
  ws.getCell('C4').value = 'below';
};
const OUTSIDE = ['A1', 'C1', 'B2', 'F2', 'B3', 'C4'];
const check = ({cells, strings}) => {
  for (const address of OUTSIDE) expect(isShared(cells[address]), address).to.equal(true);
  expect(textIn(cells.C2)).to.equal('apple');
  expect(textIn(cells.D2)).to.equal('kiwi');
  expect(cells.E2).to.include('<v>5</v>');
  expect(textIn(cells.C3)).to.equal('banana');
  expect(textIn(cells.D3)).to.equal('a link');
  expect(textIn(cells.E3)).to.equal('a note');
  // how many cells have a shared string
  if (/ count="/.test(strings)) expect(strings).to.include(` count="${OUTSIDE.length}"`);
};

const stream = async (write, options) => {
  const output = new PassThrough();
  const pieces = [];
  output.on('data', piece => pieces.push(piece));
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream: output, ...options});
  await write(wb);
  await wb.commit();
  return Buffer.concat(pieces);
};

describe('the cells that one formula fills', () => {
  const FORMULAS = {
    'an array formula': array('C2:E3'),
    'a dynamic array': array('C2:E3', {isDynamic: true}),
    'a range with $': array('$C$2:$E$3'),
    'a what-if data table': {shareType: 'dataTable', ref: 'C2:E3', dataTable: {dt2D: '1', dtr: '1', r1: 'A1', r2: 'A2'}, formula: '', result: 'apple'},
  };
  for (const [name, formula] of Object.entries(FORMULAS)) {
    it(`have their own text: ${name}`, async () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('S');
      fill(ws, formula);
      const buffer = await wb.xlsx.writeBuffer();
      check(await contentOf(buffer));
      // the workbook stays as it is
      expect(ws.getCell('C3').value).to.deep.equal(RICH);
      const again = new ExcelJS.Workbook();
      await again.xlsx.load(buffer);
      const [sheet] = again.worksheets;
      expect(sheet.getCell('D2').value).to.equal('kiwi');
      expect(sheet.getCell('C3').value).to.equal('banana');
      expect(sheet.getCell('D3').value).to.deep.equal({text: 'a link', hyperlink: 'https://example.com/'});
      check(await contentOf(await again.xlsx.writeBuffer()));
    });
  }

  it('are shared strings again without the formula', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    fill(ws, array('C2:E3'));
    await wb.xlsx.writeBuffer();
    ws.getCell('C2').value = 'no formula';
    const {cells, strings} = await contentOf(await wb.xlsx.writeBuffer());
    for (const address of ['C2', 'D2', 'C3', 'D3', 'E3']) expect(isShared(cells[address]), address).to.equal(true);
    expect(strings).to.include('<b/>');
  });

  it('in a big sheet, and only in the sheet of the formula', async () => {
    for (const count of [1, 3]) {
      const wb = new ExcelJS.Workbook();
      const sheets = Array.from({length: count}, (_, i) => wb.addWorksheet(`S${i}`));
      const ws = sheets[count - 1];
      sheets.forEach(sheet => {
        for (let r = 1; r <= 300; r++) sheet.addRow([`a${r}`, `b${r}`, `c${r}`, r]);
      });
      ws.getCell('B2').value = {formula: 'A2:B200', shareType: 'array', ref: 'B2:C200', result: 'b2'};
      // two at once, and one that starts in the last row of the first
      ws.getCell('F10').value = {formula: 'A1:A20', shareType: 'array', ref: 'F10:F29', result: 'x'};
      for (let r = 11; r < 32; r++) ws.getCell(r, 6).value = `f${r}`;
      ws.getCell('A200').value = {formula: 'A1:A2', shareType: 'array', ref: 'A200:A201', result: 'y'};
      const buffer = await wb.xlsx.writeBuffer(); // eslint-disable-line no-await-in-loop
      const {cells} = await contentOf(buffer, count); // eslint-disable-line no-await-in-loop
      for (let r = 3; r <= 300; r++) {
        const isIn = r <= 200;
        expect(textIn(cells[`B${r}`]), `B${r}`).to.equal(isIn ? `b${r}` : undefined);
        expect(textIn(cells[`C${r}`]), `C${r}`).to.equal(isIn ? `c${r}` : undefined);
        if (r !== 200) expect(textIn(cells[`A${r}`]), `A${r}`).to.equal(r === 201 ? 'a201' : undefined);
        if (r > 10 && r < 32) expect(textIn(cells[`F${r}`]), `F${r}`).to.equal(r < 30 ? `f${r}` : undefined);
      }
      if (count > 1) {
        const other = await contentOf(buffer, 1); // eslint-disable-line no-await-in-loop
        expect(Object.values(other.cells).filter(cell => textIn(cell) !== undefined)).to.deep.equal([]);
      }
      const again = new ExcelJS.Workbook();
      await again.xlsx.load(buffer); // eslint-disable-line no-await-in-loop
      again.worksheets.forEach((sheet, i) => {
        sheets[i].eachRow(row => row.eachCell(cell => {
          const {value} = sheet.getCell(cell.address);
          expect(value.result || value, cell.address).to.deep.equal(cell.value.result || cell.value);
        }));
      });
    }
  });

  it('with a range that Excel does not have, the texts are as always', async () => {
    for (const ref of ['C2', 'C2:', 'E3:C2', 'B2:E3', 'C3:E3', 'C2:XFE3', 'C2:ZZZ3', 'x', '', 'S!C2:E3', undefined]) {
      const wb = new ExcelJS.Workbook();
      fill(wb.addWorksheet('S'), array(ref));
      const {cells} = await contentOf(await wb.xlsx.writeBuffer()); // eslint-disable-line no-await-in-loop
      expect(isShared(cells.D2), ref).to.equal(true);
      expect(isShared(cells.C3), ref).to.equal(true);
    }
  });

  describe('in a stream', () => {
    for (const useSharedStrings of [true, false]) {
      for (const isEach of [true, false]) {
        it(`useSharedStrings: ${useSharedStrings}, ${isEach ? 'a commit for each row' : 'one commit'}`, async () => {
          const buffer = await stream(async wb => {
            const ws = wb.addWorksheet('S');
            fill(ws, array('C2:E3'));
            // the rows go away at different times
            for (let r = 1; isEach && r <= 4; r++) {
              ws.getRow(r).commit();
              await new Promise(resolve => setTimeout(resolve, 5)); // eslint-disable-line no-await-in-loop
            }
            ws.commit();
            fill(wb.addWorksheet('T'), 'no formula');
          }, {useStyles: true, useSharedStrings});
          const {cells} = await contentOf(buffer);
          if (useSharedStrings) OUTSIDE.forEach(address => expect(isShared(cells[address]), address).to.equal(true));
          expect(textIn(cells.D2)).to.equal('kiwi');
          expect(textIn(cells.C3)).to.equal('banana');
          expect(textIn(cells.D3)).to.equal('a link');
          expect(textIn(cells.E3)).to.equal('a note');
          const other = (await contentOf(buffer, 2)).cells;
          if (useSharedStrings) expect(isShared(other.D2) && isShared(other.C3)).to.equal(true);
          else expect(other.C3).to.include('<b/>');
        });
      }
    }
  });
});
