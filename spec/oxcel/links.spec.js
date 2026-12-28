// Links to a page, to a part of a page, and to a place in the same workbook.
const {PassThrough} = require('stream');
const {load, patch, partOf, fileOf, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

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

  it('gives a cell with two links the tooltip of its own one', async () => {
    const tips = async (one, two) => {
      const links = `<hyperlink ref="A1" r:id="rId1"${one}/><hyperlink ref="A1" r:id="rId2"${two}/>`;
      return (await load(await withLinks(links, [['a']], ['http://a.b/', 'http://c.d/']))).getWorksheet('S').getCell('A1').value;
    };
    expect(await tips(' tooltip="one"', '')).to.deep.equal({text: 'a', hyperlink: 'http://c.d/'});
    expect(await tips('', ' tooltip="two"')).to.deep.equal({text: 'a', hyperlink: 'http://c.d/', tooltip: 'two'});
  });

  it('finds each rel, in any order, and says if one is missing', async () => {
    const rows = [['a', 'b', 'c']];
    const targets = ['http://a.b/', 'http://c.d/', 'http://e.f/'];
    const read = async (one, two, three) => {
      const links = `<hyperlink ref="A1" ${one}/><hyperlink ref="B1" ${two}/><hyperlink ref="C1" ${three}/>`;
      const workbook = await load(await withLinks(links, rows, targets));
      const cells = ['A1', 'B1', 'C1'].map(address => workbook.getWorksheet('S').getCell(address).hyperlink);
      return [cells.map(link => targets.indexOf(link)), workbook.warnings.map(({feature}) => feature)];
    };
    expect(await read('r:id="rId1"', 'r:id="rId2"', 'r:id="rId3"')).to.deep.equal([[0, 1, 2], []]);
    expect(await read('r:id="rId3"', 'r:id="rId1"', 'r:id="rId1"')).to.deep.equal([[2, 0, 0], []]);
    expect(await read('r:id = "rId3"', 'r:id=\'rId2\'', 'r:id="rId1"')).to.deep.equal([[2, 1, 0], []]);
    expect(await read('r:id="rId1"', 'r:id="rId9"', 'r:id="rId3"')).to.deep.equal([[0, -1, 2], ['parts']]);
    expect(await read('r:id="rId1"', 'r:id = \'rId9\'', 'r:id="rId3"')).to.deep.equal([[0, -1, 2], ['parts']]);
  });

  describe('of a cell that has more than one', () => {
    const [ONE, TWO] = ['http://a.b/1', 'http://a.b/2'];
    const FILE = [['a', 'b'], ['c', {formula: 'A1', result: 'a'}], ['e']];
    // the first two pages have the ids 1 and 2
    const link = (ref, id, more = '') => `<hyperlink ref="${ref}" ${typeof id === 'number' ? `r:id="rId${id}"` : `location="${id}"`}${more}/>`;
    const found = async (...links) => {
      const workbook = await load(await withLinks(links.join(''), FILE, [ONE, TWO, ONE]));
      const {warnings} = workbook;
      warnings.forEach(({feature, worksheet}) => expect([feature, worksheet]).to.deep.equal(['overlappingHyperlinks', 'S']));
      return {workbook, count: warnings.map(({count}) => count), sheet: workbook.getWorksheet('S')};
    };

    it('there is one, and a warning', async () => {
      const {workbook, count, sheet} = await found(link('A1', 1), link('A1', 2), link('B1', 'S!A1'), link('B1', 1), link('A2', 'S!A1'), link('A2', 'S!A2'));
      expect(count).to.deep.equal([3]);
      expect(['A1', 'B1'].map(address => sheet.getCell(address).hyperlink)).to.deep.equal([TWO, ONE]);
      expect(linksOf(await partOf(workbook, SHEET)).match(/ref="[^"]*/g)).to.deep.equal(['ref="A1', 'ref="B1', 'ref="A2']);
      // the new file has one for each
      expect((await load(await workbook.xlsx.writeBuffer())).warnings).to.deep.equal([]);
    });

    it('it is so for a formula, a cell that is not there, and a link of many cells', async () => {
      expect((await found(link('B2', 1), link('B2', 2))).count).to.deep.equal([1]);
      expect((await found(link('D9', 1), link('D9', 2))).count).to.deep.equal([1]);
      expect((await found(link('A1:A3', 1), link('A2', 2), link('A3', 2))).count).to.deep.equal([1]);
      expect((await found(link('A2', 2), link('A1:A3', 1))).count).to.deep.equal([1]);
      expect((await found(link('A1:A3', 1), link('A2', 'S!B1'), link('A3', 'S!B1'))).count).to.deep.equal([2]);
    });

    it('there is no warning if both are the same, or if both are in the new file', async () => {
      expect((await found(link('A1', 1), link('A1', 1), link('B1', 1), link('B1', 3))).count).to.deep.equal([]);
      expect((await found(link('A1:A3', 1), link('A2', 3))).count).to.deep.equal([]);
      expect((await found(link('A1', 1), link('A1', 1, ' tooltip="tip"'))).count).to.deep.equal([1]);
      const {workbook, count} = await found(link('A1:A2', 1), link('A2:A3', 2));
      expect(count).to.deep.equal([]);
      expect(linksOf(await partOf(workbook, SHEET)).match(/ref="[^"]*/g)).to.deep.equal(['ref="A1:A2', 'ref="A2:A3']);
    });

    it('there is no warning if a link of many cells is only near another one', async () => {
      const near = [link('A1:B1', 1), link('C1', 2), link('A2:A3', 1), link('B2', 2), link('B3', 2)];
      expect((await found(...near)).count).to.deep.equal([]);
      expect((await found(...near.reverse())).count).to.deep.equal([]);
      // the last cell of a taller one, and corners in another order
      expect((await found(link('A1:B2', 1), link('B2', 2))).count).to.deep.equal([1]);
      expect((await found(link('B2:A1', 1), link('B2', 2))).count).to.deep.equal([1]);
      // it starts before the end of the first one, and its first corner after it
      expect((await found(link('A1', 1), link('B1:A2', 2))).count).to.deep.equal([1]);
    });

    it('a link with no address, or a wrong one, is no error', async () => {
      const wrong = ['', ' ref=""', ' ref="A"', ' ref="ABCDE1"', ' ref="A1:"', ' ref=":A1"', ' ref="A1:B2:C3"'].map(ref => `<hyperlink${ref} location="S!A1"/>`);
      const {warnings} = await load(await withLinks([link('A1:B1', 1), ...wrong, link('A1', 2)].join(''), FILE, [ONE, TWO]));
      expect(warnings.map(({feature, count}) => [feature, count]).sort()).to.deep.equal([['overlappingHyperlinks', 1], ['parts', 1]]);
    });

    it('merged cells keep both, until the first one gets another', async () => {
      const merge = ws => ws.mergeCells('A1:B1');
      const refsOf = async workbook => linksOf(await partOf(workbook, SHEET)).match(/ref="[^"]*/g).sort();
      for (const links of [[link('A1', 1), link('A1:B1', 'S!A2')], [link('A1:B1', 1), link('A1', 2, ' tooltip="tip"')]]) {
        const workbook = await load(await withLinks(links.join(''), [['a']], [ONE, TWO], merge));
        const worksheet = workbook.getWorksheet('S');
        expect(await refsOf(workbook)).to.deep.equal(['ref="A1', 'ref="B1']);
        worksheet.insertRow(1, ['new']);
        expect(await refsOf(workbook)).to.deep.equal(['ref="A2', 'ref="B2']);
        worksheet.getCell('A2').value = {text: 'a', hyperlink: 'http://c.d'};
        expect(await refsOf(workbook)).to.deep.equal(['ref="A2']);
      }
    });

    it('the count ends at 100', async () => {
      const times = (count, make) => Array.from({length: count}, (_k, i) => make(i + 1)).join('');
      const rows = Array.from({length: 150}, () => ['a']);
      const read = async links => (await load(await withLinks(links, rows, [ONE, TWO]))).warnings;
      for (const pair of [i => link(`A${i}`, 1) + link(`A${i}`, 2), i => link(`A${i}:B${i}`, 1) + link(`A${i}`, 2)]) {
        const [few, ...others] = await read(times(99, pair));
        const [most, ...more] = await read(times(150, pair));
        expect([others, more]).to.deep.equal([[], []]);
        expect([few.count, most.count]).to.deep.equal([99, 100]);
        expect(few.message).to.not.contain('may be more');
        expect(most.message).to.contain('may be more');
      }
      // one that goes nowhere takes no place after that either
      const workbook = await load(await withLinks(`${times(150, i => link(`A${i}`, 1) + link(`A${i}`, 2))}${link('D9', 1)}<hyperlink ref="D9"/>`, rows, [ONE, TWO]));
      expect(linksOf(await partOf(workbook, SHEET))).to.contain('ref="D9"');
    });

    it('one that goes nowhere takes no place', async () => {
      const {workbook, count} = await found(link('D9', 1), '<hyperlink ref="D9"/>');
      expect(count).to.deep.equal([]);
      expect(linksOf(await partOf(workbook, SHEET))).to.contain('ref="D9"');
    });

    it('another process says it too', async function() {
      if (!engine) this.skip();
      const file = await withLinks(link('A1', 1) + link('A1', 2), FILE, [ONE, TWO]);
      for await (const {warnings} of ExcelJS.readRows(file)) {
        expect(warnings.map(({feature, count}) => [feature, count])).to.deep.equal([['overlappingHyperlinks', 1]]);
      }
    });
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
