// The cells of a file share their fonts, fills and borders, as in ExcelJS. With `ownStyles`, who changes
// one of them inside (`cell.font.bold = true`) changes one cell.
const fs = require('fs');
const path = require('path');
const {check} = require('./package');
const {ExcelJS, load, texts, fileOf, stream, SHEET, STYLES} = require('./files');
const {patch} = require('./edit-xml');

const {engine} = verquire('engine');

const FONT = {name: 'Arial', size: 9, color: {argb: 'FF112233'}};
const FILL = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFF0000'}};
const LINE = {style: 'thin', color: {argb: 'FF000000'}};
const BORDER = {left: LINE, right: LINE, top: LINE, bottom: LINE};
const ALIGNMENT = {horizontal: 'center', wrapText: true};
const PROTECTION = {locked: false, hidden: true};
const STYLE = {font: FONT, fill: FILL, border: BORDER, alignment: ALIGNMENT, protection: PROTECTION};

// A1:C3 and the column F have one style
const file = () =>
  fileOf(ws => {
    for (const row of [1, 2, 3]) for (const col of [1, 2, 3]) Object.assign(ws.getCell(row, col), {value: row * col, style: STYLE});
    ws.getColumn(6).width = 20;
    ws.getColumn(6).style = STYLE;
    ws.getCell('F2').value = 'f';
  });
const loadOwn = async buffer => {
  const wb = new ExcelJS.Workbook();
  wb.ownStyles = true;
  await wb.xlsx.load(buffer);
  return wb;
};
const again = async wb => (await load(await wb.xlsx.writeBuffer())).worksheets[0];

// each change inside a part, and the part after it
const CHANGES = [
  ['font', part => { part.bold = true; }, {...FONT, bold: true}],
  ['font', part => { delete part.color; }, {name: 'Arial', size: 9}],
  ['font', part => { part.color.argb = 'FF00FF00'; }, {...FONT, color: {argb: 'FF00FF00'}}],
  ['fill', part => { part.fgColor = {theme: 1}; }, {...FILL, fgColor: {theme: 1}}],
  ['fill', part => { part.fgColor.argb = 'FF00FF00'; }, {...FILL, fgColor: {argb: 'FF00FF00'}}],
  ['border', part => { part.top.color.argb = 'FF00FF00'; }, {...BORDER, top: {style: 'thin', color: {argb: 'FF00FF00'}}}],
  ['border', part => { part.left.style = 'thick'; }, {...BORDER, left: {...LINE, style: 'thick'}}],
  ['alignment', part => { part.horizontal = 'right'; }, {...ALIGNMENT, horizontal: 'right'}],
  ['protection', part => { part.locked = true; }, {locked: true, hidden: true}],
];

describe('the style of a file without `ownStyles`', () => {
  // so that it costs nothing to read the styles of very many cells
  it('is the same object in all its cells', async () => {
    const [ws] = (await load(await file())).worksheets;
    const [a, b] = [ws.getCell('A1'), ws.getCell('B2')];
    expect(a.style).to.equal(b.style);
    for (const key of Object.keys(STYLE)) {
      expect(a[key]).to.equal(b[key]).and.to.equal(a.style[key]).and.to.deep.equal(STYLE[key]);
      expect(ws.getColumn(6)[key]).to.equal(ws.getColumn(6).style[key]);
    }
    a.font.bold = true;
    expect(b.font.bold).to.equal(true);
  });

  it('gives way to a new part in one cell', async () => {
    const wb = await load(await file());
    const [ws] = wb.worksheets;
    ws.getCell('A1').font = {...ws.getCell('A1').font, bold: true};
    ws.getCell('A1').font.italic = true;
    for (const sheet of [ws, await again(wb)]) {
      expect(sheet.getCell('A1').font).to.deep.equal({...FONT, bold: true, italic: true});
      for (const address of ['B1', 'C3', 'F2']) expect(sheet.getCell(address).font).to.deep.equal(FONT);
    }
  });
});

describe('the style of a file with `ownStyles`', () => {
  CHANGES.forEach(([key, change, expected]) => {
    it(`changes in one cell: ${key}, ${String(change).replace(/\s+/g, ' ')}`, async () => {
      const wb = await loadOwn(await file());
      const [ws] = wb.worksheets;
      change(ws.getCell('B2')[key]);
      const test = sheet => {
        expect(sheet.getCell('B2')[key]).to.deep.equal(expected);
        expect(sheet.getCell('B2').style[key]).to.deep.equal(expected);
        for (const address of ['A1', 'A2', 'B1', 'C2', 'F2']) {
          expect(sheet.getCell(address)[key], address).to.deep.equal(STYLE[key]);
          expect(sheet.getCell(address).style[key], address).to.deep.equal(STYLE[key]);
        }
        expect(sheet.getColumn(6)[key]).to.deep.equal(STYLE[key]);
      };
      test(ws);
      test(await again(wb));
    });
  });

  it('changes in one cell of a stream', async () => {
    const [rows] = await stream(await file(), {styles: 'cache', ownStyles: true});
    rows[0].getCell(1).font.bold = true;
    rows[1].font = rows[0].getCell(2).font;
    rows[1].font.italic = true;
    expect(rows[0].getCell(1).font).to.deep.equal({...FONT, bold: true});
    expect(rows[0].getCell(2).font).to.deep.equal({...FONT, italic: true});
    expect(rows[0].getCell(3).font).to.deep.equal(FONT);
    expect(rows[2].getCell(1).font).to.deep.equal(FONT);
  });

  // these values go to the row all at once, and are no cells yet
  it('changes in one cell of a row that came as a list', async () => {
    const wb = await loadOwn(await file());
    const [ws] = wb.worksheets;
    ws.addRow([1, 'b', null, 4, 5, 'f', 7]);
    ws.addRow([1, 'b', null, 4, 5, 'f', 7]);
    ws.getCell('F4').font.bold = true;
    for (const sheet of [ws, await again(wb)]) {
      expect(sheet.getCell('F4').font).to.deep.equal({...FONT, bold: true});
      for (const cell of [sheet.getCell('F5'), sheet.getCell('F2'), sheet.getColumn(6)]) expect(cell.font).to.deep.equal(FONT);
    }
  });

  it('changes in one cell of a stream that has the style of its row', async () => {
    const buffer = await patch(
      await fileOf(ws => Object.assign(ws.getRow(1), {style: STYLE, values: [1, 'b', 3]})),
      {[SHEET]: xml => xml.replace(/(<c r="\w+") s="\d+"/g, '$1')}
    );
    const [[row]] = await stream(buffer, {ownStyles: true});
    row.getCell(1).font.bold = true;
    expect(row.getCell(1).font).to.deep.equal({...FONT, bold: true});
    for (const {font} of [row.getCell(2), row.getCell(3), row]) expect(font).to.deep.equal(FONT);
  });

  it('is the same object each time, and it may change later', async () => {
    const wb = await loadOwn(await file());
    const [ws] = wb.worksheets;
    const [a, b] = [ws.getCell('A1'), ws.getCell('B1')];
    const fonts = [a.font, b.font];
    const {border} = a;
    expect(a.font).to.equal(fonts[0]);
    await wb.xlsx.writeBuffer();
    a.fill = {type: 'pattern', pattern: 'none'};
    a.numFmt = '0.00';
    fonts[0].bold = true;
    border.top.style = 'thick';
    fonts[1].size = 20;
    fonts[0].italic = true;
    expect(a.font).to.equal(fonts[0]);
    for (const sheet of [ws, await again(wb)]) {
      expect(sheet.getCell('A1').font).to.deep.equal({...FONT, bold: true, italic: true});
      expect(sheet.getCell('A1').border.top.style).to.equal('thick');
      expect(sheet.getCell('A1').numFmt).to.equal('0.00');
      expect(sheet.getCell('B1').font).to.deep.equal({...FONT, size: 20});
      expect(sheet.getCell('C1').font).to.deep.equal(FONT);
    }
  });

  it('is a plain object that can go to a worker', async () => {
    const [ws] = (await loadOwn(await file())).worksheets;
    const {font, border} = ws.getCell('A1');
    expect(structuredClone({font, border})).to.deep.equal({font: FONT, border: BORDER}); // eslint-disable-line no-undef
    expect(Object.getPrototypeOf(font)).to.equal(Object.prototype);
  });

  it('goes with a cell that moves, and gives way to a new one', async () => {
    const [ws] = (await loadOwn(await file())).worksheets;
    const cell = ws.getCell('A2');
    cell.font.bold = true;
    const {font} = ws.getCell('B2');
    ws.getCell('B2').font = {size: 7};
    font.bold = true;
    ws.getCell('C2').fill.pattern = 'gray125';
    ws.getCell('C2').style = {numFmt: '0'};
    ws.spliceRows(1, 1);
    expect(ws.getCell('A1').font).to.deep.equal({...FONT, bold: true});
    expect(ws.getCell('B1').font).to.deep.equal({size: 7});
    expect(ws.getCell('C1').style).to.deep.equal({numFmt: '0'});
  });

  it('changes in `cell.style` too', async () => {
    const wb = await loadOwn(await file());
    const [ws] = wb.worksheets;
    ws.getCell('A1').style.font.bold = true;
    ws.getCell('B1').style.fill = {type: 'pattern', pattern: 'none'};
    ws.getColumn(6).style.font.bold = true;
    expect(ws.getCell('A1').style).to.equal(ws.getCell('A1').style);
    for (const sheet of [ws, await again(wb)]) {
      expect(sheet.getCell('A1').font).to.deep.equal({...FONT, bold: true});
      expect(sheet.getCell('B1').fill.pattern).to.equal('none');
      expect(sheet.getCell('C1').style).to.deep.equal(STYLE);
      expect(sheet.getCell('F2').font).to.deep.equal(FONT);
    }
  });

  it('changes in a column, and not in its cells', async () => {
    const wb = await loadOwn(await file());
    const [ws] = wb.worksheets;
    ws.getCell('F3').font.size = 20;
    ws.getColumn(6).font.bold = true;
    for (const sheet of [ws, await again(wb)]) {
      expect(sheet.getColumn(6).font).to.deep.equal({...FONT, bold: true});
      expect(sheet.getCell('F2').font).to.deep.equal(FONT);
      expect(sheet.getCell('F3').font).to.deep.equal({...FONT, size: 20});
      expect(sheet.getCell('A1').font).to.deep.equal(FONT);
    }
  });

  it('changes in one row', async () => {
    const buffer = await fileOf(ws => {
      for (const number of [1, 2]) Object.assign(ws.getRow(number), {style: STYLE, values: ['a', 'b']});
    });
    const wb = await loadOwn(buffer);
    const [ws] = wb.worksheets;
    ws.getRow(1).font.bold = true;
    for (const sheet of [ws, await again(wb)]) {
      expect(sheet.getRow(1).font).to.deep.equal({...FONT, bold: true});
      expect(sheet.getRow(2).font).to.deep.equal(FONT);
      expect(sheet.getCell('A1').font).to.deep.equal(FONT);
    }
    const [rows] = await stream(buffer, {ownStyles: true});
    rows[0].font.bold = true;
    expect(rows[1].font).to.deep.equal(FONT);
  });

  // only the Rust engine reads them
  (engine && engine.readXls ? it : it.skip)('changes in one cell of an .xls', async () => {
    const buffer = fs.readFileSync(path.join(__dirname, 'data/formats.xls'));
    const cellsOf = wb => {
      const cells = [];
      wb.eachSheet(ws => ws.eachRow(row => row.eachCell(cell => cells.push(cell))));
      return cells;
    };
    const shared = cellsOf(await load(buffer));
    const first = shared.findIndex((cell, i) => cell.font && shared.findIndex(({font}) => font === cell.font) < i);
    expect(first).to.be.above(0);
    const cells = cellsOf(await loadOwn(buffer));
    const fonts = cells.map(({font}) => ({...font}));
    cells[first].font.size = 77;
    fonts[first].size = 77;
    expect(cells.map(({font}) => ({...font}))).to.deep.equal(fonts);
  });

  it('changes in all the cells of a new merge', async () => {
    const wb = await loadOwn(await file());
    const [ws] = wb.worksheets;
    ws.mergeCells('A1:B1');
    expect(ws.getCell('B1').style).to.equal(ws.getCell('A1').style);
    ws.getCell('B1').font.bold = true;
    for (const sheet of [ws, await again(wb)]) {
      for (const address of ['A1', 'B1']) expect(sheet.getCell(address).font).to.deep.equal({...FONT, bold: true});
      expect(sheet.getCell('A2').font).to.deep.equal(FONT);
    }
  });

  it('does not change the file when it is only read', async () => {
    const buffer = await file();
    const [wb, other] = [await loadOwn(buffer), await load(buffer)];
    const [ws] = wb.worksheets;
    ws.eachRow(row => row.eachCell(cell => [cell.font, cell.fill, cell.border, cell.alignment, cell.protection, row.font, cell.style]));
    expect(ws.getColumn(6).font).to.deep.equal(FONT);
    expect(ws.getCell('A1').style).to.not.equal(ws.getCell('C3').style);
    const [a, b] = [await wb.xlsx.writeBuffer(), await other.xlsx.writeBuffer()];
    await check(a);
    const parts = await texts(b);
    for (const [name, text] of Object.entries(await texts(a))) if (!name.startsWith('docProps')) expect(text, name).to.equal(parts[name]);
    expect(parts[STYLES]).to.contain('Arial');
  });
});
