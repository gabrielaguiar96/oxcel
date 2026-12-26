// Pictures of a sheet: which one is where, how big it is, and what of it is there after load and write.
const {check, relsNameOf, PNG} = require('./package');
const {load, patchFile} = require('./patch-file');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');

const PNG2 = Buffer.concat([PNG, Buffer.from('2')]);
const PNG3 = Buffer.concat([PNG, Buffer.from('3')]);

const create = (options = {}) => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('a', options);
  return {wb, ws, add: buffer => wb.addImage({buffer, extension: 'png'})};
};

const write = async wb => check(await wb.xlsx.writeBuffer());

const DRAWING1 = 'xl/drawings/drawing1.xml';

// the bytes that each picture of a drawing shows
const shown = ({text, rels, parts}, name = DRAWING1) =>
  [...text(name).matchAll(/r:embed="(\w+)"/g)].map(([, id]) => parts[rels[name][id].part]);

describe('the picture of each place', () => {
  // the engines leave a zip with such names to the original code
  const {strict} = engines;
  before(() => {
    engines.strict = false;
  });
  after(() => {
    engines.strict = strict;
  });

  it('is the one of addImage when a picture is there twice', async () => {
    const {wb, ws, add} = create();
    const [one, two] = [add(PNG), add(PNG2)];
    [two, one, one, two].forEach((id, i) => ws.addImage(id, `A${i + 1}:A${i + 1}`));
    // the first of another sheet is the last of this one
    const other = wb.addWorksheet('b');
    [two, add(PNG3), two].forEach((id, i) => {
      other.addImage(id, {tl: {col: i, row: 0}, ext: {width: 9, height: 9}, hyperlinks: {hyperlink: 'https://example.com'}});
    });
    const file = await write(wb);
    expect(shown(file)).to.deep.equal([PNG2, PNG, PNG, PNG2]);
    expect(shown(file, 'xl/drawings/drawing2.xml')).to.deep.equal([PNG2, PNG3, PNG2]);
    // one rel for each picture is enough
    expect(file.text(relsNameOf(DRAWING1)).match(/<Relationship /g)).to.have.length(2);
  });

  it('does not depend on the name of its file', async () => {
    const {wb, ws, add} = create();
    ws.addImage(add(PNG), 'A1:B2');
    ws.addBackgroundImage(add(PNG2));
    const buffer = await wb.xlsx.writeBuffer();
    const names = ['image-1.png', 'image_1.png', 'image1..png', 'Imagem 1.png', 'ação.png', 'a&b.PNG', '__proto__.png', '1.jfif2'];
    for (const name of names) {
      for (const target of [name, encodeURIComponent(name)]) {
        const inXml = target.replace(/&/g, '&amp;');
        const loaded = await load(
          await patchFile(buffer, {
            'xl/media/image1.png': null,
            'xl/media/image2.png': null,
            [`xl/media/${name}`]: PNG,
            [`xl/media/other ${name}`]: PNG2,
            [relsNameOf(DRAWING1)]: xml => xml.replace('image1.png', inXml),
            'xl/worksheets/_rels/sheet1.xml.rels': xml => xml.replace('../media/image2.png', `/xl/media/other ${inXml}`),
          })
        );
        const sheet = loaded.getWorksheet('a');
        const images = sheet.getImages().map(({imageId}) => loaded.getImage(imageId).buffer);
        expect(images, target).to.deep.equal([PNG]);
        expect(loaded.getImage(sheet.getBackgroundImageId()).buffer, target).to.deep.equal(PNG2);
        const file = await write(loaded);
        expect(shown(file), target).to.deep.equal([PNG]);
      }
    }
  });

  it('has the content type of its format', async () => {
    const {wb, ws} = create();
    const types = {png: 'image/png', PNG: 'image/png', emf: 'image/x-emf', wmf: 'image/x-wmf', bmp: 'image/bmp', svg: 'image/svg+xml'};
    Object.keys(types).forEach((extension, i) => ws.addImage(wb.addImage({buffer: extension === 'svg' ? Buffer.from('<svg/>') : PNG, extension}), {tl: {col: i, row: 0}, ext: {width: 9, height: 9}}));
    const file = await write(wb);
    Object.keys(types).forEach((extension, i) => {
      expect(file.typeOf(`xl/media/image${i + 1}.${extension}`)).to.equal(types[extension]);
    });
  });
});

describe('the place of a picture', () => {
  it('does not make rows or columns', () => {
    const {ws, add} = create();
    const id = add(PNG);
    ws.addImage(id, {tl: {col: 9.5, row: 9.5}, br: {col: 12.5, row: 15.5}});
    ws.addImage(id, {tl: {col: 2, row: 40}, ext: {width: 9, height: 9}});
    ws.getImages().forEach(({range: {tl}}) => [tl.col, tl.row, tl.colWidth, tl.rowHeight]);
    expect(ws.columnCount).to.equal(0);
    expect(ws.rowCount).to.equal(0);
    expect(ws.columns).to.equal(null);
  });

  // [col, row] => the pixels from the start of the cell
  const offsets = (ws, col, row) => {
    ws.addImage(0, {tl: {col, row}, ext: {width: 9, height: 9}});
    const {tl} = ws.getImages().pop().range;
    expect(tl.col).to.be.closeTo(col, 1e-5);
    expect(tl.row).to.be.closeTo(row, 1e-5);
    return [tl.nativeColOff / 9525, tl.nativeRowOff / 9525].map(n => +n.toFixed(2));
  };

  it('is a part of the size of the cell', () => {
    const {ws} = create();
    // the midpoint of A1
    expect(offsets(ws, 0.5, 0.5)).to.deep.equal([32, 10]);
    // 20.7109375 is the width that Excel gives to 150 pixels
    ws.getColumn(2).width = 20.7109375;
    ws.getRow(2).height = 75;
    expect(offsets(ws, 1.5, 1.5)).to.deep.equal([72.5, 50]);
    ws.getColumn(3).hidden = true;
    ws.getRow(3).hidden = true;
    ws.addImage(0, {tl: {col: 2.5, row: 2.5}, ext: {width: 9, height: 9}});
    const {tl} = ws.getImages().pop().range;
    expect([tl.col, tl.row, tl.nativeColOff, tl.nativeRowOff]).to.deep.equal([2, 2, 0, 0]);
  });

  it('knows the default size of the sheet', () => {
    const {ws} = create({properties: {defaultColWidth: 20.7109375, defaultRowHeight: 30}});
    expect(offsets(ws, 5.5, 5.5)).to.deep.equal([72.5, 20]);
  });
});

describe('the axes of a sheet', () => {
  const Axis = verquire('utils/axis');
  const {SheetSizes} = verquire('utils/sheet-sizes');

  it('find the same places as a walk over all the cells', () => {
    let seed = 7;
    const random = n => (seed = (seed * 48271) % 2147483647) % n;
    for (let round = 0; round < 200; round++) {
      const count = 1 + random(12);
      const size = random(4) ? 10 : 0;
      const all = Array.from({length: count}, () => (random(2) ? size : random(3) * 7));
      const special = all.map((own, i) => [i, own]).filter(([, own]) => own !== size);
      const axis = new Axis(size, count, special);
      const starts = all.map((_, i) => all.slice(0, i).reduce((a, b) => a + b, 0));
      const total = all.reduce((a, b) => a + b, 0);
      all.forEach((own, i) => {
        expect(axis.sizeAt(i)).to.equal(own);
        expect(axis.startOf(i)).to.equal(starts[i]);
        expect(axis.positionOf(i, 5)).to.equal(starts[i] + Math.min(5, own));
      });
      for (let position = 0; position < total; position++) {
        const index = starts.findIndex((start, i) => start <= position && position < start + all[i]);
        expect(axis.at(position), `${all} at ${position}`).to.deep.equal({index, offset: position - starts[index]});
      }
      expect(axis.at(total + 5)).to.deep.equal({index: count - 1, offset: all[count - 1]});
    }
  });

  it('know the rows of a file that nobody asked for', async () => {
    const {wb, ws} = create();
    for (let i = 11; i <= 100; i++) ws.getCell(i, 1).value = i;
    ws.getRow(50).height = 75;
    ws.getRow(60).hidden = true;
    ws.getRow(70).height = 75;
    const sheet = (await load(await wb.xlsx.writeBuffer())).worksheets[0];
    sheet.getRow(70).height = 150;
    const {rows} = new SheetSizes(sheet);
    expect(rows.startOf(200) / 9525).to.equal(196 * 20 + 100 + 200 + 20);
    expect(sheet.getRow(50).height).to.equal(75);
  });
});
