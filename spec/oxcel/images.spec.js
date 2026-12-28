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

describe('a file with an odd picture', () => {
  const NAME = 'xl/media/image1.png';
  // in a sheet twice, behind a sheet, in a cell, and one that no sheet has
  const file = async () => {
    const {wb, ws, add} = create();
    const id = add(PNG);
    ws.addImage(id, 'B2:C3');
    ws.addImage(id, {tl: {col: 4, row: 4}, ext: {width: 9, height: 9}});
    const other = wb.addWorksheet('b');
    other.addBackgroundImage(id);
    other.getCell('A1').value = {error: '#VALUE!', imageId: id};
    return wb.xlsx.writeBuffer();
  };

  it('can be written with an empty picture as it came', async () => {
    const buffer = await patchFile(await file(), {[NAME]: Buffer.alloc(0), 'xl/media/image2.png': Buffer.alloc(0)});
    const wb = await load(buffer);
    wb.worksheets[0].getCell('A1').value = 'new';
    // and once more
    for (const book of [wb, await load(await wb.xlsx.writeBuffer())]) {
      const written = await write(book);
      expect(written.parts[NAME]).to.have.length(0);
      expect(written.parts['xl/media/image2.png']).to.have.length(0);
      expect(shown(written).map(({length}) => length)).to.deep.equal([0, 0]);
      expect(book.worksheets[0].getImages()).to.have.length(2);
      expect(book.worksheets[1].getBackgroundImageId()).to.equal(0);
      expect(book.worksheets[1].getCell('A1').value.imageId).to.equal(0);
      expect(book.getImage(0).buffer).to.have.length(0);
    }
  });

  it('has one type for each extension if a picture has that of another part', async () => {
    for (const extension of ['xml', 'rels', 'vml']) {
      const name = NAME.replace('png', extension);
      const rename = text => text.replace('image1.png', `image1.${extension}`);
      const buffer = await patchFile(await file(), {
        [NAME]: null,
        [name]: PNG,
        'xl/drawings/_rels/drawing1.xml.rels': rename,
        'xl/worksheets/_rels/sheet2.xml.rels': rename,
      });
      const wb = await load(buffer);
      wb.worksheets[0].getCell('A1').note = 'a note has a .vml';
      const written = await write(wb);
      expect(written.typeOf(name)).to.match(/^image\//);
      expect(shown(written).every(data => data.equals(PNG))).to.equal(true);
    }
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

describe('how a picture looks', () => {
  const box = ({text}, name = DRAWING1) =>
    [...text(name).matchAll(/<a:xfrm([^>]*)><a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/g)].map(([, turn, ...all]) => [
      ...all.map(n => n / 9525),
      ...(turn ? [turn.trim()] : []),
    ]);

  it('has its place and size', async () => {
    const {wb, ws, add} = create();
    const id = add(PNG);
    ws.getColumn(2).width = 20.7109375;
    ws.getRow(2).height = 75;
    ws.addImage(id, 'B2:C3');
    ws.addImage(id, {tl: {col: 0.5, row: 1.5}, ext: {width: 30, height: 40}});
    expect(box(await write(wb))).to.deep.equal([[64, 20, 145 + 64, 100 + 20], [32, 70, 30, 40]]);
  });

  it('is the same after load and write', async () => {
    const {wb, ws, add} = create();
    ws.addImage(add(PNG), {tl: {col: 1, row: 1}, ext: {width: 40, height: 20}});
    const buffer = await wb.xlsx.writeBuffer();
    const looks = async change => {
      const file = await write(await load(await patchFile(buffer, {[DRAWING1]: change})));
      return {xml: file.text(DRAWING1), box: box(file)[0]};
    };
    const turned = turn => looks(xml => xml.replace('<a:xfrm>', `<a:xfrm ${turn}>`));
    expect((await turned('rot="1800000" flipH="1"')).box).to.deep.equal([64, 20, 40, 20, 'rot="1800000" flipH="1"']);
    // on its side: the same center
    expect((await turned('rot="5400000"')).box).to.deep.equal([74, 10, 20, 40, 'rot="5400000"']);
    expect((await turned('rot="16200000" flipV="1"')).box).to.deep.equal([74, 10, 20, 40, 'rot="16200000" flipV="1"']);
    expect((await turned('rot="0" flipH="0"')).box).to.deep.equal([64, 20, 40, 20]);
    expect((await turned('rot="x" flipV="x"')).box).to.deep.equal([64, 20, 40, 20]);

    const border = '<a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';
    const oval = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>';
    const {xml} = await looks(old =>
      old
        .replace('name="Picture 1"', 'name="Logo &amp; &quot;x&quot;" descr="Our logo" title="T" hidden="1"')
        .replace('cstate="print"/>', 'cstate="print"><a:lum bright="70000"/><a:extLst><a:ext uri="x"/></a:extLst></a:blip><a:srcRect l="1000" r="-5"/>')
        .replace(/<a:prstGeom.*?<\/a:prstGeom>/, `${oval}<a:noFill/>${border}<a:extLst><a:ext uri="y"/></a:extLst>`)
    );
    expect(xml).to.include('name="Logo &amp; &quot;x&quot;" descr="Our logo" hidden="1" title="T"');
    expect(xml).to.include('cstate="print"><a:lum bright="70000"/></a:blip><a:srcRect l="1000" r="-5"/><a:stretch>');
    expect(xml).to.include(`</a:xfrm>${oval}<a:noFill/>${border}</xdr:spPr>`);

    // a border that shows another picture needs a rel
    const other = await looks(old => old.replace('</a:prstGeom>', `</a:prstGeom><a:blipFill><a:blip xmlns:r="x" r:embed="rId7"/></a:blipFill>${border}`));
    expect(other.xml).not.to.include('rId7');
    expect(other.xml).to.include(border);
    expect((await looks(old => old.replace(/<xdr:spPr>.*<\/xdr:spPr>/, '<xdr:spPr/>'))).xml).to.include('<a:prstGeom prst="rect">');
  });

  it('can be only decoration', async () => {
    const {wb, ws, add} = create();
    const id = add(PNG);
    ws.addImage(id, 'A1:B2');
    ws.addImage(id, 'C1:D2');
    const mark =
      '<a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext>';
    const read = async change => {
      const again = await load(
        await patchFile(await wb.xlsx.writeBuffer(), {[DRAWING1]: xml => xml.replace('</a:extLst>', `${change}</a:extLst>`)})
      );
      return [again, (await write(again)).text(DRAWING1)];
    };
    const [again, xml] = await read(mark);
    // only the first one
    expect(xml.split('</xdr:pic>')[0]).to.include(`${mark}</a:extLst></xdr:cNvPr>`);
    expect(xml.split(mark)).to.have.length(2);
    expect(xml.match(/<a:extLst>/g)).to.have.length(2);

    const other = new ExcelJS.Workbook();
    other.addWorksheet('S').model = again.worksheets[0].model;
    expect((await write(other)).text(DRAWING1).split(mark)).to.have.length(2);

    expect((await read(mark.replace('val="1"', 'val="0"')))[1]).not.to.include('adec');
  });

  it('is nothing new in the model', async () => {
    const {wb, ws, add} = create();
    ws.addImage(add(PNG), {tl: {col: 1, row: 1}, ext: {width: 40, height: 20}});
    const again = await load(await wb.xlsx.writeBuffer());
    expect(Object.keys(again.model.worksheets[0].media[0])).to.deep.equal(['type', 'imageId', 'hyperlinks', 'range']);
    expect(Object.keys(again.model.worksheets[0])).not.to.include('sizes');
  });
});

describe('what happens to a picture when the cells change', () => {
  const anchors = ({text}) => [...text(DRAWING1).matchAll(/<xdr:(two|one)CellAnchor(?: editAs="(\w+)")?>/g)].map(([, kind, editAs]) => `${kind} ${editAs}`);

  it('is what editAs says, also for a picture with a size', async () => {
    const {wb, ws, add} = create();
    const id = add(PNG);
    ws.getColumn(3).width = 20.7109375;
    const tl = {col: 1.5, row: 1.5};
    const ext = {width: 100, height: 50};
    [undefined, 'oneCell', 'absolute', 'twoCell'].forEach(editAs => ws.addImage(id, {tl, ext, editAs}));
    const file = await write(wb);
    // only an anchor of two cells can have it: openpyxl loses all the pictures of a sheet if another one does
    expect(anchors(file)).to.deep.equal(['one undefined', 'one undefined', 'two absolute', 'two twoCell']);
    // 32 pixels in B and 68 in C, 10 in 2, 20 in 3, and 20 in 4
    const to = '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>647700</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>';
    expect(file.text(DRAWING1).split(to)).to.have.length(3);
    // the image of the user is as before
    expect(ws.getImages().map(({range}) => [range.br, range.ext])).to.deep.equal(Array(4).fill([undefined, ext]));

    const again = await load(await wb.xlsx.writeBuffer());
    const images = again.worksheets[0].getImages();
    expect(images.map(({range}) => range.editAs)).to.deep.equal(['oneCell', 'oneCell', 'absolute', 'twoCell']);
    expect(images.slice(0, 3).map(({range}) => range.ext)).to.deep.equal([ext, ext, ext]);
    // a size that changes counts more than the cell where the picture ended
    images[2].range.ext.width = 200;
    const cells = (await write(again)).text(DRAWING1).match(/<xdr:col(?:Off)?>\d+/g).slice(6, 8);
    expect(cells).to.deep.equal(['<xdr:col>3', `<xdr:colOff>${23 * 9525}`]);
  });

  it('is to move and to change with them when a file does not say it', async () => {
    const {wb, ws, add} = create();
    ws.addImage(add(PNG), 'A1:B2');
    const buffer = await patchFile(await wb.xlsx.writeBuffer(), {[DRAWING1]: xml => xml.replace(' editAs="oneCell"', '')});
    const again = await load(buffer);
    expect(again.worksheets[0].getImages()[0].range.editAs).to.equal('twoCell');
    expect(anchors(await write(again))).to.deep.equal(['two twoCell']);
  });
});

// Excel on the web shows the picture of another file when both have the same id
it('each picture has its own creationId, in all the files', async () => {
  const idsOf = async () => {
    const {wb, ws, add} = create();
    const id = add(PNG);
    for (let i = 0; i < 300; i++) ws.addImage(id, {tl: {col: i, row: 0}, ext: {width: 9, height: 9}});
    wb.addWorksheet('b').addImage(id, 'A1:A1');
    const {text} = await write(wb);
    return [DRAWING1, 'xl/drawings/drawing2.xml'].flatMap(name => text(name).match(/creationId [^>]*id="[^"]*/g));
  };
  const ids = [...(await idsOf()), ...(await idsOf())].map(text => text.slice(text.indexOf('id="') + 4));
  expect(ids).to.have.length(602);
  ids.forEach(id => expect(id).to.match(/^\{[\dA-F]{8}(-[\dA-F]{4}){3}-[\dA-F]{12}\}$/));
  expect(new Set(ids).size).to.equal(602);
});

describe('a sheet of another workbook', () => {
  it('brings its pictures', async () => {
    const source = create();
    const [one, two] = [source.add(PNG), source.add(PNG2)];
    source.ws.addImage(two, 'A1:B2');
    source.ws.addImage(two, 'C1:D2');
    source.ws.addBackgroundImage(one);
    const target = create();
    target.ws.addImage(target.add(PNG3), 'A1:A1');
    const from = await load(await source.wb.xlsx.writeBuffer());
    for (const name of ['b', 'c']) {
      const sheet = target.wb.addWorksheet(name);
      sheet.model = Object.assign({}, from.worksheets[0].model, {name});
      // with a list of the merges, as people do
      sheet.model = {...sheet.model};
    }
    // each picture once
    expect(target.wb.media).to.have.length(3);
    const file = await write(target.wb);
    expect(shown(file)).to.deep.equal([PNG3]);
    expect(shown(file, 'xl/drawings/drawing2.xml')).to.deep.equal([PNG2, PNG2]);
    expect(shown(file, 'xl/drawings/drawing3.xml')).to.deep.equal([PNG2, PNG2]);
    const again = (await load(await target.wb.xlsx.writeBuffer())).getWorksheet('c');
    expect(again.workbook.getImage(again.getBackgroundImageId()).buffer).to.deep.equal(PNG);
    // the first workbook is as it was
    expect(from.media).to.have.length(2);
    expect(shown(await write(from))).to.deep.equal([PNG2, PNG2]);
  });

  it('gives the same pictures when the model of a workbook is a copy', async () => {
    const {wb, ws, add} = create();
    ws.addImage(add(PNG), 'A1:B2');
    const copy = new ExcelJS.Workbook();
    const {model} = wb;
    copy.model = Object.assign(model, {media: model.media.map(medium => Object.assign({}, medium))});
    expect(copy.media).to.have.length(1);
    expect(shown(await write(copy))).to.deep.equal([PNG]);
  });

  it('says it when a picture is not there', async () => {
    const {wb, ws} = create();
    ws.addImage(4, 'A1:B2');
    let message;
    await wb.xlsx.writeBuffer().catch(error => ({message} = error));
    expect(message).to.equal('The sheet "a" has an image with the id 4, and the workbook has no such image');
  });
});
