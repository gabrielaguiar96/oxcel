// Merged cells: many of them, very big ones, and what a cell says about them.
const {random} = require('./random-sheet');
const {load, patch, partOf, fileOf, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');
const RangeIndex = verquire('utils/range-index');
const Merges = verquire('xlsx/xform/sheet/merges');

const withMerges = async (merges, rows = [[1]]) =>
  patch(await fileOf(rows), {
    [SHEET]: xml =>
      xml.replace(
        '</sheetData>',
        `</sheetData><mergeCells count="${merges.length}">${merges.map(ref => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells>`
      ),
  });

const mergesOf = xml => (xml.match(/<mergeCell ref="[^"]*/g) || []).map(text => text.slice(16));

const heapOf = async work => {
  const before = process.memoryUsage().heapUsed;
  const result = await work();
  return [(process.memoryUsage().heapUsed - before) / 1e6, result];
};

describe('the merges of a sheet that is written', () => {
  it('are the same by the place of a cell as by its address', () => {
    const cells = [
      ['A1', 'B1', 1, 2],
      ['A1', 'A2', 2, 1],
      ['A1', 'B2', 2, 2],
      ['AZ101', 'BA101', 101, 53],
      ['AZ101', 'BA1048576', 1048576, 53],
      ['XFC7', 'XFD7', 7, 16384],
      // the master is not the first cell
      ['D9', 'C8', 8, 3],
    ];
    const [byAddress, byPlace] = [new Merges(), new Merges()];
    byPlace.addRange('J1:K9');
    byAddress.addRange('J1:K9');
    cells.forEach(([master, address, row, col]) => {
      byAddress.add({master, address});
      byPlace.addCell(master, row, col);
    });
    expect(byPlace.mergeCells).to.deep.equal(byAddress.mergeCells);
    expect(byPlace.mergeCells).to.deep.equal(['J1:K9', 'A1:B2', 'AZ101:BA1048576', 'XFC7:XFD7', 'C8:D9']);
  });
});

describe('the index of ranges', () => {
  it('finds the same as a look at all the ranges', () => {
    const r = random(7);
    const size = max => Math.floor(max ** r());
    const some = () => {
      const top = 1 + Math.floor(r() * 2) * 60 + size(1048575);
      const left = size(16384);
      return {top, left, bottom: Math.min(1048576, top + size(2e6) - 1), right: Math.min(16384, left + size(3e4) - 1)};
    };
    const touches = (a, b) => a.top <= b.bottom && a.bottom >= b.top && a.left <= b.right && a.right >= b.left;
    for (let round = 0; round < 20; round++) {
      const index = new RangeIndex();
      const all = new Set();
      for (let i = 0; i < 150; i++) {
        const range = some();
        const found = index.find(range);
        const expected = [...all].filter(one => touches(one, range));
        expect(!!found).to.equal(expected.length > 0);
        if (found) expect(expected).to.include(found);
        if (r() > 0.7 && found) {
          index.remove(found);
          all.delete(found);
        } else if (!found || r() > 0.8) {
          index.add(range);
          all.add(range);
        }
        expect(index.size).to.equal(all.size);
      }
    }
  });

  it('knows the ranges that go and come back many times without a look, and keeps no old ones', () => {
    const index = new RangeIndex();
    const all = Array.from({length: 50}, (_, i) => ({top: i + 1, left: 1, bottom: i + 1, right: 3}));
    all.forEach(range => index.add(range));
    for (let round = 0; round < 40; round++) {
      // from the second time on, some of them stay
      all.forEach((range, i) => {
        if (round && i % 7 === round % 7) return;
        index.remove(range);
        range.top += 1;
        range.bottom += 1;
        index.add(range);
      });
      if (round % 13 === 5) all.forEach(({top}) => expect(index.findAt(top, 2)).to.include({top}));
      // eslint-disable-next-line no-underscore-dangle
      expect(index._waiting.length).to.be.below(170);
    }
    expect(index.size).to.equal(50);
    const tops = new Set(all.map(({top}) => top));
    for (let row = 1; row < 100; row++) expect(!!index.findAt(row, 1), `row ${row}`).to.equal(tops.has(row));
    all.forEach(range => index.remove(range));
    expect(index.findAt(all[0].top, 1)).to.equal(undefined);
  });

  it('finds one that moves only in its new place', () => {
    const index = new RangeIndex();
    const range = {top: 63, left: 1, bottom: 63, right: 2};
    index.add(range);
    expect(index.findAt(63, 2)).to.equal(range);
    [64, 63, 5000, 1].forEach(to => {
      const from = range.top;
      index.lift(range);
      expect(index.findAt(from, 1)).to.equal(undefined);
      range.top = to;
      range.bottom = to;
      expect(index.findAt(to, 1)).to.equal(undefined);
      index.put(range);
      if (to === 63) return;
      expect(index.findAt(from, 1)).to.equal(undefined);
      expect(index.findAt(to, 1)).to.equal(range);
    });
    index.remove(range);
    expect(index.findAt(1, 1)).to.equal(undefined);
    expect(index.size).to.equal(0);
  });
});

describe('merged cells', function() {
  this.timeout(60000);

  it('of a whole sheet do not fill the memory', async () => {
    const buffer = await withMerges(['A1:XFD1048576'], [['title', 'under'], [2]]);
    const [grown, wb] = await heapOf(() => load(buffer));
    expect(grown).to.be.below(60);
    const [ws] = wb.worksheets;
    expect(ws.getCell('ZZ9999').value).to.equal('title');
    expect(ws.getCell('ZZ9999').master.address).to.equal('A1');
    expect(ws.getCell('B1').isMerged).to.equal(true);
    expect(ws.getCell('A1').isMerged).to.equal(true);
    expect(() => ws.mergeCells('C5:D6')).to.throw('already merged');
    ws.getCell('C7').value = 'new title';
    expect(ws.getCell('A1').value).to.equal('new title');
    expect(mergesOf(await partOf(wb, SHEET))).to.deep.equal(['A1:XFD1048576']);

    ws.unMergeCells('D4');
    expect(ws.getCell('A1').isMerged).to.equal(false);
    expect(ws.getCell('B1').isMerged).to.equal(false);
    expect(ws.getCell('ZZ9998').value).to.equal(null);
    expect(ws.model.merges).to.deep.equal([]);
    expect(mergesOf(await partOf(wb, SHEET))).to.deep.equal([]);
    ws.mergeCells('C5:D6');
  });

  it('do not fill the memory together', async () => {
    const merges = Array.from({length: 200}, (_, i) => `A${i * 5000 + 1}:Z${i * 5000 + 5000}`);
    const [grown, wb] = await heapOf(async () => load(await withMerges(merges)));
    expect(grown).to.be.below(500);
    expect(wb.worksheets[0].getCell('C999999').master.address).to.equal('A995001');
    expect(mergesOf(await partOf(wb, SHEET)).sort()).to.deep.equal(merges.sort());
  });

  it('can be a whole row or column', async () => {
    const wb = await load(await withMerges(['A1:XFD1', 'A2:XFD2', 'B3:B1048576'], [[1], [2], [3, 4], [5, null, 6]]));
    const [ws] = wb.worksheets;
    expect(ws.getCell('XFD2').value).to.equal(2);
    expect(ws.getCell('B1000').value).to.equal(4);
    expect(ws.getCell('C4').value).to.equal(6);
    expect(mergesOf(await partOf(wb, SHEET)).sort()).to.deep.equal(['A1:XFD1', 'A2:XFD2', 'B3:B1048576']);
  });

  it('give an error past the last row', async () => {
    const buffer = await withMerges(['B2:C4294967296']);
    const error = await load(buffer).catch(e => e);
    expect(error.message).to.match(/rows from 1 to 1048576/);
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    expect(() => ws.mergeCells('A1:A1048577')).to.throw('rows from 1 to 1048576');
  });

  it('made by a program can be big too, with the style of the first', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B2').value = 'x';
    ws.getCell('B2').font = {bold: true};
    ws.getCell('C3').value = 'gone';
    ws.mergeCells('B2:D900000');
    expect(ws.getCell('C3').value).to.equal('x');
    expect(ws.getCell('C3').font).to.deep.equal({bold: true});
    expect(ws.getCell('D800').font).to.deep.equal({bold: true});
    expect(ws.getCell('E800').font).to.equal(undefined);
    expect(mergesOf(await partOf(wb, SHEET))).to.deep.equal(['B2:D900000']);
    expect(ws.rowCount).to.equal(800);
  });

  it('can be many', async () => {
    const merges = Array.from({length: 40000}, (_, i) => `A${i + 1}:C${i + 1}`);
    const buffer = await withMerges(merges);
    const start = Date.now();
    const wb = await load(buffer);
    // it was 90 s
    expect(Date.now() - start).to.be.below(5000);
    expect(wb.worksheets[0].model.merges).to.deep.equal(merges);

    const stream = new ExcelJS.stream.xlsx.WorkbookWriter({stream: new (require('stream').PassThrough)().resume()});
    const ws = stream.addWorksheet('S');
    for (let i = 1; i <= 20000; i++) {
      ws.getCell(i, 1).value = i;
      ws.mergeCells(i, 1, i, 2);
    }
    expect(() => ws.mergeCells('B7:C7')).to.throw('already merged');
    expect(Date.now() - start).to.be.below(10000);
    await stream.commit();
  });

  it('that overlap in a file are an error, as before', async () => {
    const error = await load(await withMerges(['A1:B2', 'B2:C3'])).catch(e => e);
    expect(error.message).to.equal('Cannot merge already merged cells');
  });
});

describe('columns of a file', () => {
  it('past the last one do not fill the memory', async () => {
    const buffer = await patch(await fileOf([[1]]), {
      [SHEET]: xml => xml.replace('<sheetData>', '<cols><col min="2" max="4294967295" width="12"/><col min="4000000000" max="4000000001" width="3"/></cols><sheetData>'),
    });
    const wb = await load(buffer);
    expect(wb.worksheets[0].columns.length).to.equal(16384);
    expect(await partOf(wb, SHEET)).to.contain('<col min="2" max="16384" width="12" customWidth="1"/>');
  });

  it('says which cell has the value and which ones do not', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.mergeCells('A1:B1');
    const look = () => ['A1', 'B1', 'C1'].map(address => worksheet.getCell(address)).map(cell => [cell.isMerged, cell.isMergeMaster, cell.isMergeChild]);
    expect(look()).to.deep.equal([[true, true, false], [true, false, true], [false, false, false]]);
    worksheet.unMergeCells('A1');
    expect(look()).to.deep.equal([[false, false, false], [false, false, false], [false, false, false]]);
  });

  it('are in the copy of a worksheet, with the borders of each cell', async () => {
    const workbook = new ExcelJS.Workbook();
    const source = workbook.addWorksheet('S');
    source.addRow(['a', null, null, 'b']);
    source.mergeCells('A1:C1');
    source.mergeCells('B3:C1048576');
    const border = side => ({[side]: {style: 'thin'}});
    source.getCell('A1').style = {border: border('left')};
    source.getCell('C1').style = {border: border('right')};
    for (const extra of [{}, {mergeCells: source.model.merges}]) {
      const copy = workbook.addWorksheet(`copy ${Object.keys(extra).length}`);
      copy.model = {...source.model, name: copy.name, ...extra};
      expect(copy.model.merges).to.deep.equal(['A1:C1', 'B3:C1048576']);
      expect(copy.getCell('C1').border).to.deep.equal(border('right'));
      expect(copy.getCell('C1').master.address).to.equal('A1');
    }
    const again = await load(await workbook.xlsx.writeBuffer());
    expect(again.getWorksheet('copy 0').model.merges).to.have.members(['A1:C1', 'B3:C1048576']);
    expect(again.getWorksheet('copy 0').getCell('C1').border).to.deep.equal(border('right'));
  });
});
