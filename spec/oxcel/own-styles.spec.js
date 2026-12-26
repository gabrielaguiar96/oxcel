// The cells of a file share their fonts, fills and borders. Who changes one of them inside
// (`cell.font.bold = true`) changes one cell.
const {check} = require('./package');
const {ExcelJS, load, texts, fileOf, stream, STYLES} = require('./files');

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

describe('a part of a style that cells share', () => {
  CHANGES.forEach(([key, change, expected]) => {
    it(`changes in one cell: ${key}, ${String(change).replace(/\s+/g, ' ')}`, async () => {
      const wb = await load(await file());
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
    const [rows] = await stream(await file());
    rows[0].getCell(1).font.bold = true;
    rows[1].font = rows[0].getCell(2).font;
    rows[1].font.italic = true;
    expect(rows[0].getCell(1).font).to.deep.equal({...FONT, bold: true});
    expect(rows[0].getCell(2).font).to.deep.equal({...FONT, italic: true});
    expect(rows[0].getCell(3).font).to.deep.equal(FONT);
    expect(rows[2].getCell(1).font).to.deep.equal(FONT);
  });

  it('is the same object each time, and it may change later', async () => {
    const wb = await load(await file());
    const [ws] = wb.worksheets;
    const [a, b] = [ws.getCell('A1'), ws.getCell('B1')];
    const fonts = [a.font, b.font];
    const border = a.border;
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
    const [ws] = (await load(await file())).worksheets;
    const {font, border} = ws.getCell('A1');
    expect(structuredClone({font, border})).to.deep.equal({font: FONT, border: BORDER}); // eslint-disable-line no-undef
    expect(Object.getPrototypeOf(font)).to.equal(Object.prototype);
  });

  it('goes with a cell that moves, and gives way to a new one', async () => {
    const [ws] = (await load(await file())).worksheets;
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

  it('changes in the style that they share too', async () => {
    const wb = await load(await file());
    const [ws] = wb.worksheets;
    const cell = ws.getCell('A1');
    expect(cell.font.bold).to.equal(undefined);
    expect(ws.getCell('B1').style).to.equal(cell.style);
    cell.style.font.bold = true;
    for (const address of ['A1', 'B1', 'C3']) expect(ws.getCell(address).font.bold).to.equal(true);
    cell.style.font = {size: 5};
    for (const sheet of [ws, await again(wb)]) for (const address of ['A1', 'B1', 'C3']) expect(sheet.getCell(address).font).to.deep.equal({size: 5});
  });

  it('changes in one cell each with `ownStyles`', async () => {
    const wb = new ExcelJS.Workbook();
    wb.ownStyles = true;
    await wb.xlsx.load(await file());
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

  it('changes in a column and in its cells', async () => {
    const wb = await load(await file());
    const [ws] = wb.worksheets;
    ws.getCell('F3').font.size = 20;
    ws.getColumn(6).font.bold = true;
    for (const sheet of [ws, await again(wb)]) {
      expect(sheet.getColumn(6).font).to.deep.equal({...FONT, bold: true});
      expect(sheet.getCell('F2').font).to.deep.equal({...FONT, bold: true});
      expect(sheet.getCell('F3').font).to.deep.equal({...FONT, size: 20});
      expect(sheet.getCell('A1').font).to.deep.equal(FONT);
    }
  });

  it('changes in all the cells of a new merge', async () => {
    const wb = await load(await file());
    const [ws] = wb.worksheets;
    ws.mergeCells('A1:B1');
    expect(ws.getCell('B1').style).to.equal(ws.getCell('A1').style);
    ws.getCell('B1').font.bold = true;
    for (const sheet of [ws, await again(wb)]) {
      for (const address of ['A1', 'B1']) expect(sheet.getCell(address).font).to.deep.equal({...FONT, bold: true});
      expect(sheet.getCell('A2').font).to.deep.equal(FONT);
    }
  });

  // `cell.font` makes a copy, and `cell.style.font` does not
  it('is not copied by what moves, copies and writes the cells', async () => {
    const wb = await load(await file());
    const [ws] = wb.worksheets;
    const prototype = Object.getPrototypeOf(ws.getCell('A1'));
    const getters = Object.keys(STYLE).map(key => [key, Object.getOwnPropertyDescriptor(prototype, key)]);
    const asked = [];
    let step;
    const steps = {
      duplicateRow: () => ws.duplicateRow(1, 2, true),
      insertRow: () => ws.insertRow(2, [1, 2], 'i'),
      spliceRows: () => ws.spliceRows(3, 1, [1, 2, 3]),
      spliceColumns: () => ws.spliceColumns(2, 1, [1], [2]),
      mergeCells: () => ws.mergeCells('A1:B2'),
      unMergeCells: () => ws.unMergeCells('A1'),
      csv: () => wb.csv.writeBuffer(),
      model: () => { new ExcelJS.Workbook().model = wb.model; },
      write: () => wb.xlsx.writeBuffer(),
    };
    try {
      getters.forEach(([key, own]) =>
        Object.defineProperty(prototype, key, {...own, get() { asked.push(`${step}: ${key}`); return own.get.call(this); }})
      );
      for (step of Object.keys(steps)) await steps[step]();
      expect(asked).to.deep.equal([]);
      step = 'here';
      expect(ws.getCell('A1').font).to.deep.equal(FONT);
      expect(asked).to.deep.equal(['here: font']);
    } finally {
      getters.forEach(([key, own]) => Object.defineProperty(prototype, key, own));
    }
  });

  it('does not change the file when it is only read', async () => {
    const buffer = await file();
    const [wb, other] = [await load(buffer), await load(buffer)];
    const [ws] = wb.worksheets;
    ws.eachRow(row => row.eachCell(cell => [cell.font, cell.fill, cell.border, cell.alignment, cell.protection, row.font, cell.style]));
    expect(ws.getColumn(6).font).to.deep.equal(FONT);
    expect(ws.getCell('A1').style).to.equal(ws.getCell('C3').style);
    const [a, b] = [await wb.xlsx.writeBuffer(), await other.xlsx.writeBuffer()];
    await check(a);
    const parts = await texts(b);
    for (const [name, text] of Object.entries(await texts(a))) if (!name.startsWith('docProps')) expect(text, name).to.equal(parts[name]);
    expect(parts[STYLES]).to.contain('Arial');
  });
});
