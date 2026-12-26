// What a file says of a cell and `cell.value` does not: the formula of a cell with a link, and the
// value of a cell that a merge covers.
const JSZip = require('jszip');
const {check} = require('./package');
const {load, patch, fileOf, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');

const RELS = 'xl/worksheets/_rels/sheet1.xml.rels';
const PAGE = 'https://a.b/';

// `cells` is {address: XML}, `merges` a list of ranges and `links` a list of addresses
const file = async (cells, {merges = [], links = []} = {}) => {
  const rows = [1, 2, 3, 4, 5, 6].map(row => {
    const own = Object.keys(cells).filter(address => +address.replace(/\D/g, '') === row);
    return `<row r="${row}">${own.map(address => cells[address]).join('')}</row>`;
  });
  const merged = merges.map(ref => `<mergeCell ref="${ref}"/>`).join('');
  const linked = links.map(ref => `<hyperlink ref="${ref}" r:id="rId1"/>`).join('');
  return patch(await fileOf([[1]]), {
    [SHEET]: xml =>
      xml
        .replace(/<sheetData>.*<\/sheetData>/, () => `<sheetData>${rows.join('')}</sheetData>${merges.length ? `<mergeCells>${merged}</mergeCells>` : ''}`)
        .replace('<pageMargins', () => `${links.length ? `<hyperlinks>${linked}</hyperlinks>` : ''}<pageMargins`),
    ...(links.length && {
      [RELS]: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${PAGE}" TargetMode="External"/></Relationships>`,
    }),
  });
};
const number = (address, value) => `<c r="${address}"><v>${value}</v></c>`;
const formula = (address, text, value, attributes = '') => `<c r="${address}"><f${attributes}>${text}</f><v>${value}</v></c>`;
const text = (address, value) => `<c r="${address}" t="inlineStr"><is><t>${value}</t></is></c>`;

const write = async workbook => (await check(await workbook.xlsx.writeBuffer())).text(SHEET);
const cellOf = (xml, address) => (new RegExp(`<c r="${address}"[^>]*?(?:/>|>.*?</c>)`).exec(xml) || [])[0];
const reopen = async workbook => load(await workbook.xlsx.writeBuffer());

describe('a cell with a formula and a link', () => {
  it('has both in the file that is written, and the value of ExcelJS', async () => {
    const cells = {
      A1: number('A1', 2),
      B1: formula('B1', 'A1*2', 4),
      C1: '<c r="C1" t="str"><f>LOWER(A1)</f><v>a2</v></c>',
      D1: '<c r="D1" t="b"><f>A1=2</f><v>1</v></c>',
      E1: '<c r="E1"><f>A9</f></c>',
    };
    let workbook = await load(await file(cells, {links: ['B1', 'C1', 'D1', 'E1']}));
    for (let i = 0; i < 2; i++) {
      const row = workbook.getWorksheet('S').getRow(1);
      expect(row.getCell(2).value).to.deep.equal({text: 4, hyperlink: PAGE});
      expect(row.getCell(3).value).to.deep.equal({text: 'a2', hyperlink: PAGE});
      const xml = await write(workbook);
      Object.keys(cells).forEach(address => expect(cellOf(xml, address)).to.equal(cells[address]));
      expect(xml.match(/<hyperlink ref="[B-E]1"/g)).to.have.length(4);
      workbook = await reopen(workbook);
    }
  });

  it('has only the new value after a change', async () => {
    const workbook = await load(await file({B1: formula('B1', 'A1*2', 4)}, {links: ['B1']}));
    workbook.getWorksheet('S').getCell('B1').value = {text: 'new', hyperlink: PAGE};
    expect(cellOf(await write(workbook), 'B1')).to.match(/<c r="B1" t="s"><v>\d+<\/v><\/c>/);
  });

  const shared = () => ({
    B1: formula('B1', 'A1*2', 4, ' t="shared" ref="B1:B3" si="0"'),
    B2: formula('B2', '', 6, ' t="shared" si="0"'),
    B3: formula('B3', '', 8, ' t="shared" si="0"'),
  });

  it('can be the first of a shared formula, or another one', async () => {
    const workbook = await load(await file(shared(), {links: ['B1', 'B3']}));
    const worksheet = workbook.getWorksheet('S');
    expect(worksheet.getCell('B2').formula).to.equal('A2*2');
    const again = await reopen(workbook);
    expect(again.getWorksheet('S').getCell('B2').formula).to.equal('A2*2');
    const xml = await write(again);
    expect(cellOf(xml, 'B1')).to.include('>A1*2</f><v>4</v>');
    expect(cellOf(xml, 'B3')).to.match(/<f t="shared" si="0"(?:\/>|><\/f>)<v>8<\/v>/);

    // the first one goes away, and the others keep their formulas
    worksheet.getCell('B1').value = 1;
    const plain = await write(workbook);
    expect(cellOf(plain, 'B2')).to.include('<f>A2*2</f>');
    expect(cellOf(plain, 'B3')).to.include('<f>A3*2</f>');
  });

  it('moves with its row, and with its worksheet', async () => {
    const workbook = await load(await file(shared(), {links: ['B1', 'B3']}));
    const worksheet = workbook.getWorksheet('S');
    worksheet.spliceRows(1, 0, []);
    const other = new ExcelJS.Workbook();
    other.addWorksheet('S').model = worksheet.model;
    for (const wb of [workbook, other]) {
      const xml = await write(wb);
      expect(cellOf(xml, 'B2')).to.include('>A1*2</f><v>4</v>');
      expect(cellOf(xml, 'B4')).to.match(/<f t="shared" si="0"(?:\/>|><\/f>)<v>8<\/v>/);
    }
    worksheet.spliceRows(2, 1);
    const xml = await write(workbook);
    expect(cellOf(xml, 'B2') + cellOf(xml, 'B3')).to.match(/<f>[^<]*<\/f><v>6<\/v>.*<f>[^<]*<\/f><v>8<\/v>/);
  });
});

describe('a link that is not in a value', () => {
  const linksOf = xml => (xml.match(/<hyperlink [^>]*>/g) || []).map(link => link.replace(/ r:id="[^"]*"| xr:uid="[^"]*"/g, ''));
  const withLinks = async (cells, links) => {
    const buffer = await file(cells, {links: ['A1']});
    return patch(buffer, {[SHEET]: xml => xml.replace(/<hyperlinks>.*<\/hyperlinks>/, () => `<hyperlinks>${links}</hyperlinks>`)});
  };
  const cells = {A1: number('A1', 1), B1: formula('B1', 'A1*2', 2)};

  it('of a formula to a place in the workbook goes with the cell', async () => {
    const link = '<hyperlink ref="B1" location="S!A1" tooltip="tip"/>';
    const workbook = await load(await withLinks(cells, link));
    const worksheet = workbook.getWorksheet('S');
    expect(worksheet.getCell('B1').value).to.deep.equal({formula: 'A1*2', result: 2});
    expect(linksOf(await write(workbook))).to.deep.equal(['<hyperlink ref="B1" tooltip="tip" location="S!A1"/>']);
    worksheet.spliceRows(1, 0, []);
    const other = new ExcelJS.Workbook();
    other.addWorksheet('S').model = worksheet.model;
    for (const wb of [workbook, other, await reopen(workbook)]) {
      expect(linksOf(await write(wb))).to.deep.equal(['<hyperlink ref="B2" tooltip="tip" location="S!A1"/>']);
    }
    worksheet.getCell('B2').value = 5;
    expect(linksOf(await write(workbook))).to.deep.equal([]);
  });

  it('of a cell that is not in the file stays, and the one of an empty value does not', async () => {
    const workbook = await load(await withLinks(cells, '<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="C3" r:id="rId1"/><hyperlink ref="D9" location="S!A1"/>'));
    const worksheet = workbook.getWorksheet('S');
    expect(worksheet.rowCount).to.equal(6);
    worksheet.getCell('A1').value = null;
    expect(linksOf(await write(workbook))).to.deep.equal(['<hyperlink ref="C3"/>', '<hyperlink ref="D9" location="S!A1"/>']);
    worksheet.getCell('C3').value = 'text';
    expect(linksOf(await write(workbook))).to.deep.equal(['<hyperlink ref="D9" location="S!A1"/>']);
  });

  it('of many cells is one link again', async () => {
    const workbook = await load(await withLinks(cells, '<hyperlink ref="A1:C3" r:id="rId1" display="all"/>'));
    const worksheet = workbook.getWorksheet('S');
    expect(worksheet.getCell('A1').hyperlink).to.equal(PAGE);
    expect(linksOf(await write(workbook))).to.deep.equal(['<hyperlink ref="A1:C3" display="all"/>']);
    worksheet.spliceRows(2, 0, []);
    expect(linksOf(await write(workbook))).to.deep.equal(['<hyperlink ref="A1:C4" display="all"/>']);
  });
});

describe('a value that a merge covers', () => {
  const cells = {
    A1: text('A1', 'title'),
    B1: number('B1', 5),
    C1: text('C1', 'under'),
    A2: formula('A2', 'B1+1', 6),
    B2: '<c r="B2" t="b"><v>1</v></c>',
    C2: '<c r="C2" t="e"><v>#N/A</v></c>',
  };
  const inFile = async wb => {
    const zip = await check(await wb.xlsx.writeBuffer());
    const xml = zip.text(SHEET);
    const strings = zip.text('xl/sharedStrings.xml').match(/<si>.*?<\/si>/g);
    return address => (cellOf(xml, address) || '').replace(/ s="\d+"/, '').replace(/ t="s"><v>(\d+)<\/v>/, (_all, i) => `>${/<t[^>]*>(.*?)<\/t>/.exec(strings[i])[1]}`);
  };

  it('is still in the file, and nobody sees it', async () => {
    let workbook = await load(await file(cells, {merges: ['A1:C2'], links: ['C1']}));
    for (let i = 0; i < 2; i++) {
      const worksheet = workbook.getWorksheet('S');
      expect(worksheet.getCell('B1').value).to.equal('title');
      expect(worksheet.getCell('B1').type).to.equal(ExcelJS.ValueType.Merge);
      const cell = await inFile(workbook);
      expect(cell('A1')).to.equal('<c r="A1">title</c>');
      expect(cell('B1')).to.equal(cells.B1);
      expect(cell('C1')).to.equal('<c r="C1">under</c>');
      expect(cell('A2')).to.equal(cells.A2);
      expect(cell('B2')).to.equal(cells.B2);
      expect(cell('C2')).to.equal(cells.C2);
      workbook = i ? workbook : await reopen(workbook);
    }
  });

  it('goes with its row and its worksheet, and away with the merge', async () => {
    const workbook = await load(await file(cells, {merges: ['A1:C2']}));
    const worksheet = workbook.getWorksheet('S');
    const other = new ExcelJS.Workbook();
    other.addWorksheet('S').model = JSON.parse(JSON.stringify(worksheet.model));
    expect((await inFile(other))('B1')).to.equal(cells.B1);

    worksheet.spliceRows(1, 0, []); // all of it moves
    expect((await inFile(workbook))('B2')).to.equal(number('B2', 5));
    worksheet.spliceRows(3, 0, []); // a new row comes in the middle
    let cell = await inFile(workbook);
    expect(cell('B2')).to.equal(number('B2', 5));
    expect(cell('A4')).to.equal(formula('A4', 'B1+1', 6));
    expect(cell('B3')).not.to.include('<v>');

    worksheet.unMergeCells('A2');
    expect(worksheet.getCell('B2').value).to.equal(null);
    worksheet.mergeCells('A2:C4');
    cell = await inFile(workbook);
    expect(cell('B2') + cell('A4')).not.to.match(/<[vf]>/);
    worksheet.spliceRows(3, 0, []); // and it does not come back
    cell = await inFile(workbook);
    expect(cell('B2') + cell('A5')).not.to.match(/<[vf]>/);
  });

  it('can have a part of a shared formula', async () => {
    const workbook = await load(
      await file(
        {
          A1: formula('A1', 'D1*2', 1),
          B1: formula('B1', 'E1*2', 4, ' t="shared" ref="B1:B4" si="0"'),
          B2: formula('B2', '', 6, ' t="shared" si="0"'),
          A3: number('A3', 3),
          B3: formula('B3', '', 8, ' t="shared" si="0"'),
          B4: formula('B4', '', 9, ' t="shared" si="0"'),
        },
        {merges: ['A1:B1', 'A3:B3']}
      )
    );
    const worksheet = workbook.getWorksheet('S');
    expect(worksheet.getCell('B4').formula).to.equal('E4*2');
    worksheet.spliceRows(1, 0, []);
    const xml = await write(workbook);
    expect(cellOf(xml, 'B2')).to.include('<f>E1*2</f><v>4</v>');
    expect(cellOf(xml, 'B4')).to.include('<f>E3*2</f><v>8</v>');
  });

  it('is there in a merge of a whole column too', async () => {
    const workbook = await load(await file(cells, {merges: ['A1:C1048576']}));
    expect(workbook.getWorksheet('S').getCell('B1').value).to.equal('title');
    const cell = await inFile(workbook);
    expect(cell('B1')).to.equal(cells.B1);
    expect(cell('C2')).to.equal(cells.C2);
  });

  it('goes away when the program merges the cells, as in Excel', async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    worksheet.addRow([1, 2]);
    worksheet.mergeCells('A1:B1');
    expect(cellOf(await write(workbook), 'B1')).to.equal('<c r="B1"/>');
  });
});

describe('what goes with rows and columns', () => {
  const sheet = async (cells, change) => patch(await file(cells), {[SHEET]: change});
  const FILTER = '<autoFilter ref="A1:D6"><filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="3"/></customFilters></filterColumn><filterColumn colId="3"><filters><filter val="x"/></filters></filterColumn></autoFilter>';
  const withFilter = () => sheet({A1: number('A1', 1), D1: number('D1', 1), A6: number('A6', 1)}, xml => xml.replace('</sheetData>', () => `</sheetData>${FILTER}`));
  const filterOf = xml => (/<autoFilter[^>]*\/>|<autoFilter.*?<\/autoFilter>/.exec(xml) || [])[0];

  it('takes the criteria of a filter along', async () => {
    const workbook = await load(await withFilter());
    const worksheet = workbook.getWorksheet('S');
    expect(filterOf(await write(workbook))).to.equal(FILTER);
    worksheet.insertRow(2, ['new']);
    worksheet.spliceColumns(2, 0, [1]);
    expect(filterOf(await write(workbook))).to.equal(FILTER.replace('D6', 'E7').replace('"3"><filters', '"4"><filters').replace('colId="1"', 'colId="2"'));
    worksheet.spliceColumns(1, 1); // the first one goes away
    worksheet.spliceColumns(2, 1); // and one with a criterion
    expect(filterOf(await write(workbook))).to.match(/^<autoFilter ref="A1:C7"><filterColumn colId="2"><filters>/);
    expect(workbook.warnings).to.deep.equal([]);
  });

  it('says that the criteria are not there with another range', async () => {
    const workbook = await load(await withFilter());
    workbook.getWorksheet('S').autoFilter = 'A1:C3';
    expect(filterOf(await write(workbook))).to.equal('<autoFilter ref="A1:C3"/>');
    expect(workbook.warnings.map(({feature, worksheet}) => [feature, worksheet])).to.deep.equal([['filters', 'S']]);
    const other = await load(await withFilter());
    other.getWorksheet('S').autoFilter = null;
    expect(filterOf(await write(other))).to.equal(undefined);
    expect(other.warnings).to.deep.equal([]);
  });

  // `collapsed` belongs to the row or column after the group
  const GROUPS = {rows: '<row r="2" hidden="1" outlineLevel="1"/><row r="3" collapsed="1"/><row r="4" outlineLevel="2"/>', cols: '<cols><col min="2" max="3" width="9.5" hidden="1" customWidth="1" outlineLevel="1"/><col min="4" max="4" width="9.5" customWidth="1" collapsed="1"/><col min="5" max="5" width="9.5" customWidth="1"/></cols>'};
  const withGroups = () =>
    sheet({A1: number('A1', 1)}, xml =>
      xml.replace(/<sheetFormatPr[^>]*>/, '<sheetFormatPr defaultRowHeight="15" outlineLevelRow="2" outlineLevelCol="1"/>').replace(/(<cols>.*<\/cols>)?<sheetData>/, () => `${GROUPS.cols}<sheetData>`).replace(/<row r="2">.*<\/sheetData>/, () => `${GROUPS.rows}</sheetData>`)
    );
  const groupsOf = xml => ({
    rows: (xml.match(/<row [^>]*>/g) || []).map(tag => [/ r="(\d+)/, / outlineLevel="(\d)/, / collapsed="(\d)/].map(pattern => +(pattern.exec(tag) || [])[1] || 0)).filter(([, level, collapsed]) => level || collapsed),
    cols: (xml.match(/<col [^>]*>/g) || []).map(tag => [/ min="(\d+)/, / outlineLevel="(\d)/, / collapsed="(\d)/].map(pattern => +(pattern.exec(tag) || [])[1] || 0)),
  });

  it('writes the groups as they are in the file', async () => {
    const workbook = await load(await withGroups());
    const worksheet = workbook.getWorksheet('S');
    const expected = {rows: [[2, 1, 0], [3, 0, 1], [4, 2, 0]], cols: [[2, 1, 0], [4, 0, 1], [5, 0, 0]]};
    expect(groupsOf(await write(workbook))).to.deep.equal(expected);
    const other = new ExcelJS.Workbook();
    other.addWorksheet('S').model = worksheet.model;
    expect(groupsOf(await write(other))).to.deep.equal(expected);
    worksheet.spliceRows(1, 0, []);
    worksheet.spliceColumns(1, 0, []);
    expect(groupsOf(await write(workbook))).to.deep.equal({rows: [[3, 1, 0], [4, 0, 1], [5, 2, 0]], cols: [[3, 1, 0], [5, 0, 1], [6, 0, 0]]});
  });

  it('gives a new group what ExcelJS gives it', async () => {
    const workbook = await load(await withGroups());
    const worksheet = workbook.getWorksheet('S');
    worksheet.properties.outlineLevelRow = 1;
    worksheet.getRow(1).outlineLevel = 1;
    expect(worksheet.getRow(1).collapsed).to.equal(true);
    expect(groupsOf(await write(workbook)).rows[0]).to.deep.equal([1, 1, 1]);
  });
});

describe('a table that never had a row of totals', () => {
  it('stays so until it has one', async () => {
    const TABLE = 'xl/tables/table1.xml';
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('S').addTable({name: 'T', ref: 'A1', columns: [{name: 'x'}, {name: 'y'}], rows: [[1, 2]]});
    const buffer = await patch(await workbook.xlsx.writeBuffer(), {[TABLE]: xml => xml.replace('totalsRowShown="1"', 'totalsRowShown="0"')});
    const shownIn = async wb => (/ totalsRow(?:Shown|Count)="[^"]*"/g.exec((await check(await wb.xlsx.writeBuffer())).text(TABLE)) || []).join();
    const read = await load(buffer);
    expect(await shownIn(read)).to.equal(' totalsRowShown="0"');
    const table = read.getWorksheet('S').getTable('T');
    table.totalsRow = true;
    table.commit();
    expect(await shownIn(read)).to.equal(' totalsRowCount="1"');
  });
});

describe('how a note of a file looks', () => {
  const looksOf = async workbook => {
    const written = await check(await workbook.xlsx.writeBuffer());
    const [name] = Object.keys(written.parts).filter(part => /vmlDrawing[^/]*$/.test(part));
    return written.text(name).match(/visibility:\s*\w+|<x:Visible\s*\/>/g);
  };

  it('is so in the file, and in the next one', async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    worksheet.addRows([[1, 2], [3, 4]]);
    worksheet.getCell('A1').note = {texts: [{text: 'seen'}], visible: true};
    worksheet.getCell('B2').note = {texts: [{text: 'not seen'}]};
    const expected = ['visibility:visible', '<x:Visible/>', 'visibility:hidden'];
    expect(await looksOf(workbook)).to.deep.equal(expected);
    const again = await load(await workbook.xlsx.writeBuffer());
    expect(await looksOf(again)).to.deep.equal(expected);
    // the user can hide it
    again.worksheets[0].getCell('A1').note = {texts: [{text: 'seen'}], visible: false};
    expect(await looksOf(again)).to.deep.equal(['visibility:hidden', 'visibility:hidden']);
  });

  it('is kept if the parts of the file have other names', async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    worksheet.addTable({name: 'T', ref: 'A1', columns: [{name: 'x'}], rows: [[1]]});
    worksheet.getCell('A1').note = 'one';
    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    const move = async (from, to, change) => {
      zip.file(to, change(await zip.file(from).async('string')));
      zip.remove(from);
    };
    // as openpyxl does it
    await move('xl/comments1.xml', 'xl/comments/comment1.xml', xml => xml.replace('<text>', '<text><!-- -->'));
    await move('xl/drawings/vmlDrawing1.vml', 'xl/drawings/commentsDrawing1.vml', xml => xml.replace('fillcolor="infoBackground [80]"', 'fillcolor="#ffffe1"'));
    const changed = await patch(await zip.generateAsync({type: 'nodebuffer'}), {
      'xl/tables/table1.xml': xml => xml.replace('<table ', '<table comment="kept" '),
      'xl/worksheets/_rels/sheet1.xml.rels': xml =>
        xml.replace('../comments1.xml', '/xl/comments/comment1.xml').replace('../drawings/vmlDrawing1.vml', '/xl/drawings/commentsDrawing1.vml').replace('../tables/', '/xl/tables/'),
      '[Content_Types].xml': xml => xml.replace('/xl/comments1.xml', '/xl/comments/comment1.xml'),
    });
    const written = await check(await (await load(changed)).xlsx.writeBuffer());
    const [name] = Object.keys(written.parts).filter(part => /vmlDrawing[^/]*$/.test(part));
    expect(written.text(name)).to.include('fillcolor="#ffffe1"');
    expect(written.text('xl/tables/table1.xml')).to.include('comment="kept"');
  });

  it('keeps its color and is still visible with another text or another size', async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    worksheet.addRow([1]);
    worksheet.getCell('A1').note = {texts: [{font: {bold: true}, text: 'one'}], visible: true};
    const buffer = await patch(await workbook.xlsx.writeBuffer(), {
      'xl/drawings/vmlDrawing1.vml': xml => xml.replace('fillcolor="infoBackground [80]"', 'fillcolor="#ff0000"'),
    });
    const read = await load(buffer);
    const cell = read.worksheets[0].getCell('A1');
    expect(cell.note.visible).to.equal(true);
    for (const change of [{}, {texts: [{font: {bold: true}, text: 'two'}]}, {size: {width: 300, height: 200}}]) {
      cell.note = {...cell.note, ...change};
      const written = await check(await read.xlsx.writeBuffer());
      const [name] = Object.keys(written.parts).filter(part => /vmlDrawing[^/]*$/.test(part));
      expect(written.text(name)).to.include('fillcolor="#ff0000"').and.to.include('visibility:visible').and.to.include('<x:Visible');
      if (change.size) expect(written.text(name)).to.include('width:225pt;height:150pt');
    }
  });
});

describe('the names of who made a file', () => {
  const CORE = 'docProps/core.xml';
  const empty = async () => patch(await fileOf([[1]]), {[CORE]: xml => xml.replace(/<dc:creator>.*?<\/dc:creator>/, '<dc:creator></dc:creator>').replace(/<cp:lastModifiedBy>.*?<\/cp:lastModifiedBy>/, '<cp:lastModifiedBy></cp:lastModifiedBy>')});
  const coreOf = async workbook => (await check(await workbook.xlsx.writeBuffer())).text(CORE);

  it('stay empty if they were', async () => {
    const workbook = await load(await empty());
    expect(workbook.model.creator).to.equal('Unknown'); // as in ExcelJS
    expect(await coreOf(workbook)).not.to.match(/Unknown|ExcelJS/);
    workbook.creator = 'Ana';
    expect(await coreOf(workbook)).to.include('<dc:creator>Ana</dc:creator>');
    expect(await coreOf(new ExcelJS.Workbook().addWorksheet('S').workbook)).to.include('<dc:creator>Unknown</dc:creator>');
  });
});


describe('the arrow of a field of a pivot table', () => {
  it('stays on its cell, also with a new font', async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    worksheet.addRow(['Region', 'Day', 'Sum']);
    worksheet.getCell('A1').font = {bold: true};
    worksheet.getCell('B1').numFmt = '0.00';
    const made = await patch(await workbook.xlsx.writeBuffer(), {
      // one with a format, and one that has nothing else
      'xl/styles.xml': xml => xml.replace(/(<cellXfs count=")\d+("><xf .*?\/>)(<xf )/, '$14$2<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" pivotButton="1"/>$3pivotButton="1" '),
      [SHEET]: xml => xml.replace('r="B1" s="2"', 'r="B1" s="1"').replace(/r="A1" s="1"/, 'r="A1" s="2"'),
    });
    const again = await load(made);
    const buttons = async book => {
      const {text: textOf} = await check(await book.xlsx.writeBuffer());
      const xfs = /<cellXfs.*?<\/cellXfs>/
        .exec(textOf('xl/styles.xml'))[0]
        .split('<xf ')
        .slice(1);
      return ['A1', 'B1', 'C1'].map(address => {
        const [, style = 0] = / s="(\d+)"/.exec(cellOf(textOf(SHEET), address)) || [];
        return xfs[style].includes('pivotButton="1"');
      });
    };
    expect(await buttons(again)).to.deep.equal([true, true, false]);
    again.worksheets[0].getCell('B1').font = {italic: true};
    expect(await buttons(await reopen(again))).to.deep.equal([true, true, false]);
  });
});
