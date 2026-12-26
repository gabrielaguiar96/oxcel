// Pictures in a cell, "Place in Cell" of Excel, and not over it. The files have the parts and the
// names that Excel gives them.
const {check, PNG} = require('./package');
const {load, patchFile, streamed} = require('./patch-file');

const ExcelJS = verquire('exceljs');

const PNG2 = Buffer.concat([PNG, Buffer.from('2')]);

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RICH = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const rel = (id, type, target) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
const bk = i => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`;
const override = (name, type) => `<Override PartName="/xl/${name}" ContentType="application/${type}+xml"/>`;

// Three rich values: a stock, a picture with a text, and one without. The metadata has a dynamic
// array before them, and the media are in another order than the values
const PARTS = {
  'xl/metadata.xml': `${HEAD}<metadata xmlns="${MAIN}" xmlns:xlrd="${RICH}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="2"><metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/><metadataType name="XLRICHVALUE" minSupportedVersion="120000"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><futureMetadata name="XLRICHVALUE" count="3">${bk(0)}${bk(1)}${bk(2)}</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata><valueMetadata count="3"><bk><rc t="2" v="0"/></bk><bk><rc t="2" v="1"/></bk><bk><rc t="2" v="2"/></bk></valueMetadata></metadata>`,
  'xl/richData/rdrichvalue.xml': `${HEAD}<rvData xmlns="${RICH}" count="3"><rv s="0"><v>1</v><v>0</v></rv><rv s="1"><v>1</v><v>5</v><v>a &amp; b</v></rv><rv s="2"><v>0</v><v>5</v></rv></rvData>`,
  'xl/richData/rdrichvaluestructure.xml': `${HEAD}<rvStructures xmlns="${RICH}" count="3"><s t="_stock"><k n="price"/><k n="x"/></s><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="Text" t="s"/></s><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>`,
  'xl/richData/richValueRel.xml': `${HEAD}<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${REL}"><rel r:id="rId2"/><rel r:id="rId1"/></richValueRels>`,
  'xl/richData/_rels/richValueRel.xml.rels': `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', `${REL}/image`, '../media/image1.png')}${rel('rId2', `${REL}/image`, '../media/image2.png')}</Relationships>`,
};

const cell = (address, vm) => `<c r="${address}" s="1" t="e" vm="${vm}"><v>#VALUE!</v></c>`;

const withPictures = async (changes = {}) => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('a');
  ws.getCell('A1').value = 1;
  ws.getCell('B1').font = {bold: true};
  ws.getCell('B1').value = 2;
  wb.addImage({buffer: PNG, extension: 'png'});
  wb.addImage({buffer: PNG2, extension: 'png'});
  return patchFile(await wb.xlsx.writeBuffer(), {
    ...PARTS,
    'xl/worksheets/sheet1.xml': xml =>
      xml.replace(
        /<sheetData>.*<\/sheetData>/,
        `<sheetData><row r="1"><c r="A1"><v>1</v></c>${cell('B1', 2)}</row><row r="5">${cell('A5', 3)}${cell('C5', 1)}${cell('D5', 99)}</row></sheetData>`
      ),
    'xl/_rels/workbook.xml.rels': xml =>
      xml.replace(
        '</Relationships>',
        `${rel('rId91', `${REL}/sheetMetadata`, 'metadata.xml')}${rel(
          'rId92',
          'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel',
          'richData/richValueRel.xml'
        )}${rel(
          'rId93',
          'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue',
          'richData/rdrichvalue.xml'
        )}${rel(
          'rId94',
          'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure',
          'richData/rdrichvaluestructure.xml'
        )}</Relationships>`
      ),
    '[Content_Types].xml': xml =>
      xml.replace(
        '</Types>',
        `${override('metadata.xml', 'vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata')}${[
          'richValueRel',
          'rdrichvalue',
          'rdrichvaluestructure',
        ]
          .map(name => override(`richData/${name}.xml`, `vnd.ms-excel.${name.toLowerCase()}`))
          .join('')}</Types>`
      ),
    ...changes,
  });
};

const VALUES = {
  B1: {error: '#VALUE!', imageId: 0, altText: 'a & b'},
  A5: {error: '#VALUE!', imageId: 1},
  C5: {error: '#VALUE!'},
  D5: {error: '#VALUE!'},
};

const valuesOf = ws => {
  const values = {};
  ws.eachRow(row =>
    row.eachCell(({address, value}) => {
      if (value && value.error) values[address] = value;
    })
  );
  return values;
};

describe('pictures in cells', () => {
  it('are in the value of the cell', async () => {
    const wb = await load(await withPictures());
    const ws = wb.worksheets[0];
    expect(valuesOf(ws)).to.deep.equal(VALUES);
    expect(ws.getCell('A1').value).to.equal(1);
    expect(ws.getCell('B1').font.bold).to.equal(true);
    expect(wb.getImage(ws.getCell('B1').value.imageId).buffer).to.deep.equal(PNG);
    expect(wb.getImage(ws.getCell('A5').value.imageId).buffer).to.deep.equal(PNG2);
    expect(ws.getImages()).to.deep.equal([]);
  });

  it('are there after load and write', async () => {
    const wb = await load(await withPictures());
    for (let time = 0; time < 2; time++) {
      const buffer = await wb.xlsx.writeBuffer();
      const file = await check(buffer);
      const sheet = file.text('xl/worksheets/sheet1.xml');
      // the stock is still there, and a number that is not in the list is gone
      expect(sheet.match(/ vm="\d+"/g)).to.deep.equal([' vm="2"', ' vm="3"', ' vm="1"']);
      expect(sheet).to.match(/<c r="B1" s="\d+" vm="2" t="e"><v>#VALUE!<\/v><\/c>/);
      expect(file.text('xl/richData/rdrichvalue.xml')).to.include('<v>a &amp; b</v>');
      const again = await load(buffer);
      expect(valuesOf(again.worksheets[0])).to.deep.equal(VALUES);
      expect(again.getImage(0).buffer).to.deep.equal(PNG);
      expect(again.getImage(1).buffer).to.deep.equal(PNG2);
    }
  });

  it('go with the cell, and away with its value', async () => {
    const wb = await load(await withPictures());
    const ws = wb.worksheets[0];
    ws.spliceRows(3, 0, [], []);
    ws.getCell('B1').value = 'text';
    const file = await check(await wb.xlsx.writeBuffer());
    expect(file.text('xl/worksheets/sheet1.xml').match(/<c r="\w+"[^>]* vm="\d+"/g)).to.have.length(2);
    expect(file.text('xl/worksheets/sheet1.xml')).to.match(/<c r="A7"[^>]* vm="3"/);

    ws.getCell('A7').value = null;
    ws.getCell('C7').value = null;
    const {parts} = await check(await wb.xlsx.writeBuffer());
    expect(Object.keys(parts).filter(name => /metadata|richData/.test(name))).to.deep.equal([]);
  });

  it('can be new', async () => {
    const wb = new ExcelJS.Workbook();
    const imageId = wb.addImage({buffer: PNG, extension: 'png'});
    const ws = wb.addWorksheet('a');
    ['A1', 'B2', 'C3'].forEach(address => {
      ws.getCell(address).value = {error: '#VALUE!', imageId};
    });
    ws.getCell('D4').value = {error: '#VALUE!', imageId, altText: 'one'};
    ws.getCell('E5').value = {error: '#VALUE!', imageId: 7};
    const buffer = await wb.xlsx.writeBuffer();
    expect((await check(buffer)).text('xl/worksheets/sheet1.xml').match(/ vm="\d+"/g)).to.deep.equal(
      [1, 1, 1, 2].map(vm => ` vm="${vm}"`)
    );
    const again = (await load(buffer)).worksheets[0];
    expect(again.getCell('B2').value).to.deep.equal({error: '#VALUE!', imageId: 0});
    expect(again.getCell('D4').value).to.deep.equal({error: '#VALUE!', imageId: 0, altText: 'one'});
    expect(again.getCell('E5').value).to.deep.equal({error: '#VALUE!'});
  });

  it('can be next to a dynamic array', async () => {
    const wb = await load(
      await withPictures({
        'xl/worksheets/sheet1.xml': xml =>
          xml.replace(
            /<sheetData>.*<\/sheetData>/,
            `<sheetData><row r="1"><c r="A1" cm="1"><f t="array" ref="A1:A2">_xlfn._xlws.SORT(D1:D2)</f><v>1</v></c>${cell('B1', 2)}</row><row r="2"><c r="A2"><v>2</v></c></row></sheetData>`
          ),
      })
    );
    for (let time = 0; time < 2; time++) {
      const buffer = await wb.xlsx.writeBuffer();
      const file = await check(buffer);
      const sheet = file.text('xl/worksheets/sheet1.xml');
      expect(sheet).to.match(/<c r="A1"[^>]* cm="1"/);
      expect(sheet).to.match(/<c r="B1"[^>]* vm="2"/);
      const metadata = file.text('xl/metadata.xml');
      expect(metadata.match(/metadataType name="\w+"/g)).to.deep.equal(['metadataType name="XLDAPR"', 'metadataType name="XLRICHVALUE"']);
      expect(metadata).to.include('<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>');
      expect(file.text('xl/_rels/workbook.xml.rels').match(/sheetMetadata"/g)).to.have.length(1);
      expect(file.text('[Content_Types].xml').match(/"\/xl\/metadata\.xml"/g)).to.have.length(1);
      const ws = (await load(buffer)).worksheets[0];
      expect(ws.getCell('B1').value).to.deep.equal(VALUES.B1);
      expect(ws.getCell('A1').model.isDynamic).to.equal(true);
    }
  });

  it('can be new in a file that has some', async () => {
    const wb = await load(await withPictures());
    const [ws] = wb.worksheets;
    const buffer = Buffer.concat([PNG, Buffer.from('3')]);
    const imageId = wb.addImage({buffer, extension: 'png'});
    ws.getCell('E5').value = {error: '#VALUE!', imageId, altText: 'new'};
    ws.getCell('E6').value = {error: '#VALUE!', imageId: 0};
    ws.getCell('G6').value = {formula: '_xlfn.UNIQUE(A2:A9)', result: 1, shareType: 'array', ref: 'G6:G7', isDynamic: true};
    let written;
    for (const book of [wb, wb, null]) {
      const file = await check((written = await (book || (await load(written))).xlsx.writeBuffer()));
      const sheet = file.text('xl/worksheets/sheet1.xml');
      expect(sheet.match(/ [cv]m="\d+"/g)).to.deep.equal([2, 3, 1, 4, 5].map(vm => ` vm="${vm}"`).concat(' cm="1"'));
      // the stock is as it was
      expect(file.text('xl/richData/rdrichvalue.xml')).to.include('<rv s="0"><v>1</v><v>0</v></rv>').and.to.include('count="5"');
      const again = await load(written);
      const pictureOf = address => {
        const {imageId: id, altText} = again.worksheets[0].getCell(address).value;
        return [again.getImage(id).buffer.toString('base64'), altText];
      };
      expect(pictureOf('E5')).to.deep.equal([buffer.toString('base64'), 'new']);
      expect(pictureOf('E6')).to.deep.equal([PNG.toString('base64'), undefined]);
      expect(pictureOf('A5')).to.deep.equal([PNG2.toString('base64'), undefined]);
    }
  });

  it('go to another workbook with the sheet, or with the value', async () => {
    const wb = await load(await withPictures());
    const [ws] = wb.worksheets;
    ws.getCell('E5').value = {error: '#VALUE!', imageId: wb.addImage({buffer: PNG2, extension: 'png'}), altText: 'new'};
    const picturesOf = (book, sheet) =>
      ['B1', 'A5', 'E5'].map(address => {
        const {imageId, altText} = sheet.getCell(address).value;
        return [book.getImage(imageId).buffer.toString('base64'), altText];
      });
    const expected = picturesOf(wb, ws);

    const other = new ExcelJS.Workbook();
    other.addImage({buffer: Buffer.concat([PNG, Buffer.from('x')]), extension: 'png'});
    const copy = other.addWorksheet('b');
    copy.model = Object.assign(ws.model, {name: 'b'});
    const cells = other.addWorksheet('c');
    ['B1', 'A5', 'E5'].forEach(address => {
      cells.getCell(address).value = ws.getCell(address).value;
    });
    // each picture once, and the first workbook is as before
    expect(other.model.media).to.have.length(4);
    expect(wb.model.media).to.have.length(3);
    expect(picturesOf(wb, ws)).to.deep.equal(expected);

    await check(await other.xlsx.writeBuffer());
    const again = await load(await other.xlsx.writeBuffer());
    [other, again].forEach(book =>
      book.worksheets.forEach(sheet => expect(picturesOf(book, sheet)).to.deep.equal(expected))
    );
    expect(copy.getCell('C5').value).to.deep.equal({error: '#VALUE!'});
  });

  it('go with the model of a workbook', async () => {
    const wb = new ExcelJS.Workbook();
    [PNG, PNG2].forEach(buffer => wb.addImage({buffer, extension: 'png'}));
    const ws = wb.addWorksheet('a');
    // not in the order of the media
    ws.getCell('A1').value = {error: '#VALUE!', imageId: 1};
    ws.getCell('A2').value = {error: '#VALUE!', imageId: 0};
    const picturesOf = book =>
      ['A1', 'A2'].map(address => book.getImage(book.worksheets[0].getCell(address).value.imageId).buffer.toString('base64'));
    const expected = [PNG2, PNG].map(buffer => buffer.toString('base64'));

    const used = new ExcelJS.Workbook();
    used.addImage({buffer: Buffer.concat([PNG, Buffer.from('x')]), extension: 'png'});
    for (const other of [new ExcelJS.Workbook(), used]) {
      other.model = wb.model;
      expect(picturesOf(other)).to.deep.equal(expected);
      expect(other.model.media).to.have.length(2);
      expect(picturesOf(await load(await other.xlsx.writeBuffer()))).to.deep.equal(expected);
    }
    expect(picturesOf(wb)).to.deep.equal(expected);
  });

  it('are what `imageId` says when it changes', async () => {
    const wb = await load(await withPictures());
    const [ws] = wb.worksheets;
    ws.getCell('B1').value.imageId = 1;
    ws.getCell('A5').value = {...ws.getCell('A5').value, imageId: 0};
    const [again] = (await load(await wb.xlsx.writeBuffer())).worksheets;
    expect(['B1', 'A5'].map(address => again.getCell(address).value.imageId)).to.deep.equal(
      // the media are in the order of the file
      ['B1', 'A5'].map(address => ws.getCell(address).value.imageId)
    );
  });

  it('are errors for the streaming writer', async () => {
    const buffer = await streamed(wb => {
      wb.addWorksheet('a').getCell('A1').value = {error: '#VALUE!', imageId: 0};
    });
    expect((await check(buffer)).text('xl/worksheets/sheet1.xml')).to.include('<c r="A1" t="e"><v>#VALUE!</v></c>');
  });

  it('are not read from broken parts', async () => {
    const broken = {
      'xl/metadata.xml': '<metadata><valueMetadata><bk><rc t="1" v="0"/></bk>',
      'xl/richData/rdrichvalue.xml': `<rvData xmlns="${RICH}"><v>1</v><rv s="9"/><rv/></rvData>`,
      'xl/richData/rdrichvaluestructure.xml': `<rvStructures xmlns="${RICH}"><k n="x"/><s t="_localImage"/></rvStructures>`,
      'xl/richData/richValueRel.xml': '<richValueRels><rel/></richValueRels>',
      'xl/richData/_rels/richValueRel.xml.rels': PARTS['xl/richData/_rels/richValueRel.xml.rels'].replace(/\.\.\/media/g, '../../..'),
    };
    for (const name of Object.keys(broken)) {
      for (const change of [broken[name], null]) {
        const wb = await load(await withPictures({[name]: change}));
        expect(valuesOf(wb.worksheets[0]).A5).to.deep.equal({error: '#VALUE!'});
        await check(await wb.xlsx.writeBuffer());
      }
    }
  });
});
