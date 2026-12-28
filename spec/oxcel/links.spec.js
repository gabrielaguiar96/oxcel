// Links to a page, to a part of a page, and to a place in the same workbook.
const {PassThrough} = require('stream');
const {load, patch, partOf, fileOf, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');

const RELS = 'xl/worksheets/_rels/sheet1.xml.rels';
const PAGE = 'https://a.b/?x=1&y';

const withLinks = async (links, rows, targets = [], edit) => {
  const file = await fileOf(rows, edit);
  const changes = {[SHEET]: xml => xml.replace('<pageMargins', () => `<hyperlinks>${links}</hyperlinks><pageMargins`)};
  if (targets.length) {
    changes[RELS] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${targets.map((target, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${target}" TargetMode="External"/>`).join('')}</Relationships>`;
  }
  return patch(file, changes);
};
const linksOf = xml => (xml.match(/<hyperlink [^>]*>/g) || []).join('');

describe('links', () => {
  it('keeps the part after the #', async () => {
    const workbook = await load(await withLinks('<hyperlink ref="A1" r:id="rId1" location="/case/1"/>', [['case']], ['https://a.b/']));
    expect(workbook.getWorksheet('S').getCell('A1').value).to.deep.equal({text: 'case', hyperlink: 'https://a.b/#/case/1'});
    expect(await partOf(workbook, RELS)).to.contain('Target="https://a.b/#/case/1"');
    expect(linksOf(await partOf(workbook, SHEET))).to.equal('<hyperlink ref="A1" r:id="rId1"/>');
    const again = await load(await workbook.xlsx.writeBuffer());
    expect(again.getWorksheet('S').getCell('A1').hyperlink).to.equal('https://a.b/#/case/1');
  });

  it('reads and writes the links to a place in the workbook', async () => {
    const links = '<hyperlink ref="A1" location="T!B2" tooltip="tip"/><hyperlink ref="B1" location="\'My sheet\'!A1:B2"/><hyperlink ref="C1" location="name"/><hyperlink ref="D1" location="T!A1"/>';
    const workbook = await load(await withLinks(links, [['a', 1, 'c', {formula: 'A1', result: 'x'}]]));
    const row = workbook.getWorksheet('S').getRow(1);
    expect([1, 2, 3].map(n => row.getCell(n).hyperlink)).to.deep.equal(['#T!B2', '#\'My sheet\'!A1:B2', '#name']);
    // a formula is worth more than its link
    expect(row.getCell(4).formula).to.equal('A1');
    expect(linksOf(await partOf(workbook, SHEET))).to.equal(
      '<hyperlink ref="A1" tooltip="tip" location="T!B2"/><hyperlink ref="B1" location="&apos;My sheet&apos;!A1:B2"/><hyperlink ref="C1" location="name"/><hyperlink ref="D1" location="T!A1"/>'
    );
    expect(await partOf(workbook, RELS)).to.equal(undefined);
  });

  it('knows which links are places', async () => {
    const targets = ['#T!B2', 'T!B2', '#name', 'https://a.b/x!A1', 'https://a.b/#T!A1', 'other.xlsx#T!A1', 'mailto:a@b.c', '#'];
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('S').addRow(targets.map(hyperlink => ({text: 'x', hyperlink})));
    const xml = await partOf(workbook, SHEET);
    expect((xml.match(/location="[^"]*/g) || []).map(text => text.slice(10))).to.deep.equal(['T!B2', 'T!B2', 'name']);
    expect((await partOf(workbook, RELS)).match(/Target="[^"]*/g).map(text => text.slice(8))).to.deep.equal(targets.slice(3));
    const again = (await load(await workbook.xlsx.writeBuffer())).getWorksheet('S');
    expect(again.getRow(1).values.slice(1).map(({hyperlink}) => hyperlink)).to.deep.equal(['#T!B2', '#T!B2', ...targets.slice(2)]);
  });

  it('does not double what ExcelJS wrote', async () => {
    const file = await withLinks('<hyperlink ref="A1" r:id="rId1" location="#T!B2"/><hyperlink ref="B1" r:id="rId2" location="T!B2"/>', [['a', 'b']], ['#T!B2', 'T!B2']);
    const row = (await load(file)).getWorksheet('S').getRow(1);
    expect([row.getCell(1).hyperlink, row.getCell(2).hyperlink]).to.deep.equal(['#T!B2', '#T!B2']);
  });

  it('gives a link of many cells to each one that has a value', async () => {
    const bold = ws => {
      ws.getCell('A3').font = {bold: true};
      ws.mergeCells('D1:E1');
    };
    const links = '<hyperlink ref="A1:B4" r:id="rId1"/><hyperlink ref="D1:E1" r:id="rId2"/><hyperlink ref="A5:XFD1048576" location="T!A1"/>';
    const rows = [['a', 2, 'no', 'merged'], [null, {formula: 'A1', result: 'a'}], [], ['x'], ['y']];
    const workbook = await load(await withLinks(links, rows, [PAGE.replace('&', '&amp;'), 'http://c.d'], bold));
    const worksheet = workbook.getWorksheet('S');
    const link = address => worksheet.getCell(address).hyperlink;
    expect(['A1', 'B1', 'C1', 'D1', 'A3', 'A4', 'A5'].map(link)).to.deep.equal([PAGE, PAGE, undefined, 'http://c.d', undefined, PAGE, '#T!A1']);
    expect(worksheet.getCell('B2').formula).to.equal('A1');
    expect(worksheet.getCell('A3').font).to.deep.equal({bold: true});
    expect(worksheet.getCell('E1').master.address).to.equal('D1');
    expect(worksheet.rowCount).to.equal(5);
    expect(linksOf(await partOf(workbook, SHEET)).match(/ref="[^"]*/g)).to.deep.equal(['ref="A1:B4', 'ref="D1:E1', 'ref="A5:XFD1048576']);
    // a new value takes the link of its cell, and the others keep it. The formula and the empty cells are some of them
    worksheet.getCell('A1').value = 'no link';
    expect(linksOf(await partOf(workbook, SHEET)).match(/ref="[^"]*/g).sort()).to.deep.equal(['ref="A2:B4', 'ref="A5:XFD1048576', 'ref="B1', 'ref="D1:E1']);
    // the cells below a merged one have no value of their own
    worksheet.getCell('D1').value = 'no link';
    expect(linksOf(await partOf(workbook, SHEET))).to.not.match(/ref="[DE]1/);
  });

  it('keeps what is left of a link of many cells', async () => {
    const targets = ['http://a.b/', 'http://c.d/'];
    const pairs = xml => (xml.match(/<hyperlink [^>]*>/g) || []).map(tag => `${/ref="([^"]*)/.exec(tag)[1]} ${/r:id/.test(tag) ? 'page' : 'place'}`).sort();
    for (const value of ['text', {formula: '1+1', result: 2}]) {
      // A1 has a link of its own, and B1 is empty
      const workbook = await load(await withLinks('<hyperlink ref="A1:B1" location="S!C1"/><hyperlink ref="A1" r:id="rId1"/>', [[value]], targets));
      expect(workbook.getWorksheet('S').getCell('A1').hyperlink).to.equal('http://a.b/');
      const expected = ['A1 page', 'B1 place'];
      expect(pairs(await partOf(workbook, SHEET))).to.deep.equal(expected);
      expect(pairs(await partOf(await load(await workbook.xlsx.writeBuffer()), SHEET))).to.deep.equal(expected);
    }
    // the rows that lose the same cells are one link again
    const workbook = await load(await withLinks('<hyperlink ref="A1:D5000" r:id="rId1"/>', Array.from({length: 4000}, () => ['x', 'x']), targets));
    const worksheet = workbook.getWorksheet('S');
    for (let i = 2; i <= 3000; i++) worksheet.getCell(i, 2).value = i;
    worksheet.getCell('D4000').value = 'other';
    expect(pairs(await partOf(workbook, SHEET))).to.deep.equal(['A1:D1 page', 'A2:A3000 page', 'A3001:D3999 page', 'A4000:C4000 page', 'A4001:D5000 page', 'C2:D3000 page']);
  });

  it('opens a file with a link outside of the sheet', async () => {
    const inside = '<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="C1:XFD1" location="S!A1"/>';
    const outside = ['ref="XFE1" r:id="rId1"', 'ref="XFE1" location="S!A1"', 'ref="B2:ZZZ9" r:id="rId1"', 'ref="ZZZ9:B2" location="S!A1"', 'r:id="rId1"'];
    const read = async links => load(await withLinks(links.map(link => `<hyperlink ${link}/>`).join('') + inside, [['a']], ['http://a.b/']));
    const check = async (workbook, message) => {
      expect(workbook.warnings).to.deep.equal([{feature: 'parts', worksheet: 'S', count: 1, message: `${message} not in the workbook, because the sheet has no such cells`}]);
      expect(workbook.getWorksheet('S').getCell('A1').hyperlink).to.equal('http://a.b/');
      expect(linksOf(await partOf(workbook, SHEET)).match(/ref="[^"]*/g)).to.deep.equal(['ref="A1', 'ref="C1:XFD1']);
    };
    for (const link of outside) await check(await read([link]), '1 link is');
    await check(await read(outside), '5 links are');
  });

  it('keeps the tooltip', async () => {
    const links = [
      '<hyperlink ref="A1" r:id="rId1" tooltip="a &amp; b"/>',
      '<hyperlink ref="B1" tooltip="place" location="T!A1"/>',
      '<hyperlink ref="A2:B2" r:id="rId2" tooltip="many"/>',
    ].join('');
    const workbook = await load(await withLinks(links, [['a', 'b'], ['c', 'd']], ['http://a.b/', 'http://c.d/']));
    const cells = ['A1', 'B1', 'A2', 'B2'];
    const values = book => cells.map(address => book.getWorksheet('S').getCell(address).value);
    const expected = [
      {text: 'a', hyperlink: 'http://a.b/', tooltip: 'a & b'},
      {text: 'b', hyperlink: '#T!A1', tooltip: 'place'},
      {text: 'c', hyperlink: 'http://c.d/', tooltip: 'many'},
      {text: 'd', hyperlink: 'http://c.d/', tooltip: 'many'},
    ];
    expect(values(workbook)).to.deep.equal(expected);
    expect(values(await load(await workbook.xlsx.writeBuffer()))).to.deep.equal(expected);
  });

  it('reads many links of whole columns in little time', async () => {
    const links = Array.from({length: 20000}, (_k, i) => `<hyperlink ref="A${i + 1}:XFD1048576" location="T!A${i + 1}"/>`).join('');
    const rows = Array.from({length: 2000}, (_k, i) => [i, 'x']);
    const start = Date.now();
    const workbook = await load(await withLinks(links, rows));
    await workbook.xlsx.writeBuffer();
    expect(workbook.getWorksheet('S').getCell('B2000').hyperlink).to.match(/^#T!A\d+$/);
    expect(Date.now() - start).to.be.below(5000);
  });

  it('reads many links to pages in little time', async () => {
    const pages = Array.from({length: 40000}, (_k, i) => `http://a.b/${i}`);
    const links = pages.map((_page, i) => `<hyperlink ref="A${i + 1}" r:id="rId${i + 1}"/>`).join('');
    const bytes = await withLinks(links, [['x']], pages);
    const start = Date.now();
    const workbook = await load(bytes);
    expect(Date.now() - start).to.be.below(3000);
    expect(workbook.getWorksheet('S').getCell('A1').hyperlink).to.equal(pages[0]);
    expect(linksOf(await partOf(workbook, SHEET))).to.contain('<hyperlink ref="A40000" ');
  });

  it('streams the same', async () => {
    const stream = new PassThrough();
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk));
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    const worksheet = workbook.addWorksheet('S');
    worksheet.addRow([{text: 'in', hyperlink: '#S!A2', tooltip: 'tip'}, {text: 'out', hyperlink: PAGE}]).commit();
    await workbook.commit();
    const again = await load(Buffer.concat(chunks));
    const xml = await partOf(again, SHEET);
    expect(linksOf(xml)).to.equal('<hyperlink ref="A1" tooltip="tip" location="S!A2"/><hyperlink ref="B1" r:id="rId1"/>');
    expect(again.getWorksheet('S').getCell('B1').hyperlink).to.equal(PAGE);
  });
});
