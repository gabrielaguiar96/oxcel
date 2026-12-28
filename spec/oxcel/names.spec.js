// Defined names: very big ones, names of one sheet, and names that are not a list of ranges.
const {load, patch, partOf, fileOf, BOOK} = require('./edit-xml');
const {build, check, chart, chartFrame, anchor, drawing, rels, types} = require('./package');

const ExcelJS = verquire('exceljs');
const DefinedNames = verquire('doc/defined-names');

const withNames = async (names, edit) =>
  patch(await fileOf([[1, 2], [3, 4]], edit), {
    [BOOK]: xml => xml.replace(/<definedNames>.*<\/definedNames>/, '').replace('</sheets>', `</sheets><definedNames>${names}</definedNames>`),
  });

const namesOf = async workbook => {
  const xml = await partOf(workbook, BOOK);
  return (xml.match(/<definedName .*?<\/definedName>/g) || []).join('');
};

const roundTrip = async (names, edit) => namesOf(await load(await withNames(names, edit)));

describe('defined names', () => {
  it('a name of a whole sheet has no matrix of all its cells', async () => {
    const names = [1, 2, 3].map(i => `<definedName name="all${i}">S!$A$1:$XFD$1048576</definedName>`).join('');
    const workbook = await load(await withNames(names));
    const worksheet = workbook.getWorksheet('S');
    expect(worksheet.getCell('B2').names).to.deep.equal(['all1', 'all2', 'all3']);
    expect(workbook.definedNames.getRanges('all1').ranges).to.deep.equal(['S!$A$1:$XFD$1048576']);
    expect(await namesOf(workbook)).to.equal(names);

    worksheet.getCell('B2').removeName('all2');
    expect(worksheet.getCell('B2').names).to.deep.equal(['all1', 'all3']);
    expect(worksheet.getCell('C2').names).to.deep.equal(['all1', 'all2', 'all3']);
    expect(workbook.definedNames.getRanges('all2').ranges).to.deep.equal([
      'S!$A$1:$XFD$1',
      'S!$A$2',
      'S!$C$2:$XFD$2',
      'S!$A$3:$XFD$1048576',
    ]);
  });

  it('many names together have no matrix of all their cells', async () => {
    const names = Array.from({length: 3000}, (_, i) => `<definedName name="n${i}">S!$A$1:$J$1000</definedName>`).join('');
    const before = process.memoryUsage().heapUsed;
    const workbook = await load(await withNames(names));
    expect((process.memoryUsage().heapUsed - before) / 1e6).to.be.below(150);
    expect(workbook.getWorksheet('S').getCell('J1000').names).to.have.length(3000);
  });

  it('a splice does the same to a big name as to a small one', () => {
    const moves = [[1, 0, 2], [3, 2, 0], [4, 1, 1], [2, 3, 1], [1, 1, 0], [30, 2, 2], [6, 0, 1], [5, 1, 0]];
    ['spliceRows', 'spliceColumns'].forEach(splice => {
      moves.forEach(move => {
        const small = new DefinedNames();
        small.add('S!B3:G9', 'n');
        const big = new DefinedNames();
        big.getMatrix('n').addRange({sheetName: 'S', top: 3, left: 2, bottom: 9, right: 7});
        [small, big].forEach(names => names[splice]('S', ...move));
        expect(big.model, `${splice} ${move}`).to.deep.equal(small.model);
      });
    });
  });

  it('keeps names that are not a list of ranges', async () => {
    const names = [
      '<definedName name="columns">S!$A:$B</definedName>',
      '<definedName name="dynamic" comment="a &amp; b">OFFSET(S!$A$1,0,0,COUNTA(S!$A:$A),1)</definedName>',
      '<definedName name="hiddenOne" hidden="1">S!$A$1</definedName>',
      '<definedName name="lost">S!#REF!</definedName>',
      '<definedName name="relative">S!A1</definedName>',
      '<definedName name="tax">0.21</definedName>',
      '<definedName name="text">&quot;a, b&quot;</definedName>',
      '<definedName name="two">S!$A$1,S!$B$2</definedName>',
      '<definedName name="year">Sales[2020]</definedName>',
    ].join('');
    expect(await roundTrip(names)).to.equal(names);
  });

  it('keeps all that a name says about itself', async () => {
    const names = [
      '<definedName name="a" comment="c" customMenu="m" description="d" help="h" hidden="1" statusBar="s">S!$A$1</definedName>',
      '<definedName name="b" function="1" functionGroupId="14" hidden="1" shortcutKey="k" vbProcedure="1">#REF!</definedName>',
      '<definedName name="c" hidden="0" publishToServer="1" workbookParameter="1" xlm="1">s!$A$1:$B$2</definedName>',
      '<definedName name="d" function="1" xlm="1">#N/A</definedName>',
    ].join('');
    const attributes = xml => [...xml.matchAll(/<definedName (.*?)>(.*?)</g)].map(([, all, text]) => [all.split(' ').sort(), text]);
    expect(attributes(await roundTrip(names))).to.deep.equal(attributes(names));
  });

  it('keeps the hidden name of a filter, and it follows the filter', async () => {
    const filter = ref => `<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">${ref}</definedName>`;
    const edit = (_, workbook) => {
      workbook.addWorksheet('T').autoFilter = 'A1:B9';
    };
    const file = await withNames(filter('T!$A$1:$B$9'), edit);
    const workbook = await load(file);
    const worksheet = workbook.getWorksheet('T');
    expect(await namesOf(workbook)).to.equal(filter('T!$A$1:$B$9'));
    worksheet.autoFilter = {from: {row: 2, column: 1}, to: 'D5'};
    expect(await namesOf(workbook)).to.equal(filter('T!$A$2:$D$5'));
    worksheet.name = "It's";
    expect((await namesOf(workbook)).replace(/&apos;/g, "'")).to.equal(filter("'It''s'!$A$2:$D$5"));
    // the filter goes away, but Excel leaves the name
    worksheet.name = 'T';
    worksheet.autoFilter = null;
    expect(await namesOf(workbook)).to.equal(filter('T!$A$1:$B$9'));
    workbook.removeWorksheet('T');
    expect(await namesOf(workbook)).to.equal('');
  });

  it('reads a long name in no time', async () => {
    const bits = ["'", "''", 'a', '$A$1,', "'S'!$A$1:$B$2,", '[1]', '[1]a', '(', ':', '#'];
    const names = bits.map((bit, i) => `<definedName name="n${i}">${bit.repeat(100000 / bit.length)}</definedName>`);
    const file = await withNames(names.join(''));
    const start = Date.now();
    await namesOf(await load(file));
    expect(Date.now() - start).to.be.below(2000);
  });

  it('drops names that need what is not in the file any more', async () => {
    const names = [
      '<definedName name="book">[1]Other!$A$1</definedName>',
      '<definedName name="book2">SUM(\'[2]Other one\'!$A$1)</definedName>',
      '<definedName name="macro" function="1" xlm="1">Macro1!$A$1</definedName>',
      '<definedName name="macro2" xlm="1">\'Macro 1\'!$A$1:$B$2</definedName>',
    ].join('');
    expect(await roundTrip(names)).to.equal('');
  });

  it('keeps names of macros in a file with macros, and only there', async () => {
    const macro = '<definedName name="Total" function="1" hidden="1" vbProcedure="1">#REF!</definedName>';
    const names = `${macro}<definedName name="tax">0.21</definedName>`;
    const workbook = await load(
      await build({
        type: types.xlsm,
        sheets: [{name: 'S'}],
        workbookRels: {rId9: ['vba', 'vbaProject.bin']},
        parts: {'xl/vbaProject.bin': [Buffer.from([1, 2, 3]), types.vba]},
        names: `${names}<definedName name="old" xlm="1" function="1">Macro1!$A$1</definedName>`,
      })
    );
    const book = async options => (await check(await workbook.xlsx.writeBuffer(options))).text('xl/workbook.xml');
    expect(await book({macros: true})).to.include(`<definedNames>${names}</definedNames>`);
    expect(await book()).to.include('<definedNames><definedName name="tax">0.21</definedName></definedNames>');
  });

  it('keeps names of another workbook while the link to it is there', async () => {
    const names =
      '<definedName name="far">[1]Other!$A$1</definedName><definedName name="far2">\'[1]Other one\'!$A$1</definedName>';
    const file = await build({
      sheets: [{name: 'S'}],
      workbookRels: {rId7: ['externalLink', 'externalLinks/externalLink1.xml']},
      workbook: '<externalReferences><externalReference r:id="rId7"/></externalReferences>',
      names,
      parts: {
        'xl/externalLinks/externalLink1.xml': [
          '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></externalLink>',
          types.externalLink,
        ],
        'xl/externalLinks/_rels/externalLink1.xml.rels': rels({rId1: ['externalPath', 'book1.xlsx', 'External']}),
      },
    });
    const workbook = await load(file);
    const text = (await check(await workbook.xlsx.writeBuffer())).text('xl/workbook.xml');
    expect(text.replace(/&apos;/g, "'")).to.include(`<definedNames>${names}</definedNames>`);
  });

  it('counts the chart sheets that are written too', async () => {
    const name = place => `<definedName name="n" localSheetId="${place}">B!$A$1</definedName>`;
    const workbook = await load(
      await build({
        sheets: [{name: 'A'}, {name: 'C', chartsheet: true, drawing: '../drawings/drawing1.xml'}, {name: 'B'}],
        names: name(2),
        parts: {
          'xl/drawings/drawing1.xml': [drawing(anchor([0, 0], chartFrame(2, 'rId1'))), types.drawing],
          'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['chart', '../charts/chart1.xml']}),
          'xl/charts/chart1.xml': [chart({sheet: 'B'}), types.chart],
        },
      })
    );
    expect(workbook.model.definedNames[0].localSheetId).to.equal(1);
    expect(await namesOf(workbook)).to.equal(name(2));
    workbook.removeWorksheet('A');
    expect(await namesOf(workbook)).to.equal(name(1));
  });

  it('keeps the same name for all the sheets and for each of them', async () => {
    const names = [
      '<definedName name="n">S!$A$1</definedName>',
      '<definedName name="n" localSheetId="0">S!$A$2</definedName>',
      '<definedName name="n" localSheetId="1">T!$B$1</definedName>',
    ].join('');
    const edit = (_, workbook) => workbook.addWorksheet('T');
    expect(await roundTrip(names, edit)).to.equal(names);

    const workbook = await load(await withNames(names, edit));
    expect(workbook.definedNames.getRanges('n').ranges).to.deep.equal(['S!$A$1']);
    const cell = workbook.getWorksheet('S').getCell('A2');
    cell.names = [...cell.names];
    expect(await namesOf(workbook)).to.equal(names);

    workbook.removeWorksheet(workbook.getWorksheet('S').id);
    const left = await namesOf(workbook);
    expect(left).to.contain('<definedName name="n" localSheetId="0">T!$B$1</definedName>');
    expect(left).not.to.contain('$A$2');
  });

  it('writes the same names if somebody looks at them before or not', async () => {
    const names = [
      '<definedName name="twice">S!$A$1</definedName>',
      '<definedName name="n" localSheetId="0">S!$B$2:$A$1</definedName>',
      '<definedName name="twice">S!$A$1:$A$3,S!$B$1</definedName>',
      '<definedName name="one" hidden="1">S!$A$1:$A$1</definedName>',
      '<definedName name="quoted">\'It\'\'s\'!$A$1</definedName>',
      '<definedName name="far">S!$ZZZ$1</definedName>',
      '<definedName name="whole">S!$A:$A</definedName>',
      '<definedName name="tax">0.21</definedName>',
    ].join('');
    const file = await withNames(names);
    const [untouched, looked] = [await load(file), await load(file)];
    looked.definedNames.forEach(() => {});
    expect(looked.getWorksheet('S').getCell('A1').names).to.deep.equal(['twice', 'n', 'one']);
    const written = await namesOf(untouched);
    expect(written).to.equal(await namesOf(looked));
    expect(written).to.contain('<definedName name="n" localSheetId="0">S!$A$1:$B$2</definedName>');
    expect(written).to.contain('<definedName name="one" hidden="1">S!$A$1</definedName>');
    expect(untouched.model.definedNames).to.deep.equal(looked.model.definedNames);
    // and a change after it is written
    untouched.getWorksheet('S').getCell('C3').name = 'new';
    untouched.getWorksheet('S').spliceRows(1, 0, []);
    expect(await namesOf(untouched)).to.contain('<definedName name="new">S!$C$4</definedName>').and.to.contain('S!$A$2:$A$4,S!$B$2');
  });

  it('copies them with the model', async () => {
    const names = '<definedName name="n" localSheetId="1" hidden="1">T!$B$1</definedName><definedName name="tax">0.21</definedName>';
    const workbook = await load(await withNames(names, (_, book) => book.addWorksheet('T')));
    const copy = new ExcelJS.Workbook();
    copy.model = {...workbook.model, definedNames: JSON.parse(JSON.stringify(workbook.model.definedNames))};
    expect(await namesOf(copy)).to.equal(names);
  });

  it('knows the sheet of a name if a chart sheet comes before it', async () => {
    const names =
      '<definedName name="_xlnm.Print_Area" localSheetId="2">T!$A$1:$B$2</definedName><definedName name="n" localSheetId="2">T!$B$1</definedName>';
    const file = await patch(await withNames(names, (_, book) => book.addWorksheet('T')), {
      [BOOK]: xml => xml.replace('<sheet ', '<sheet name="Chart" sheetId="9" r:id="rId99"/><sheet '),
    });
    const workbook = await load(file);
    expect(workbook.getWorksheet('T').pageSetup.printArea).to.equal('A1:B2');
    expect(await namesOf(workbook)).to.contain('<definedName name="n" localSheetId="1">T!$B$1</definedName>');
  });

  it('keeps a print area that is a formula, until there is another one', async () => {
    const names = '<definedName name="_xlnm.Print_Area" localSheetId="0">OFFSET(S!$A$1,0,0,2,2)</definedName>';
    const workbook = await load(await withNames(names));
    expect(await namesOf(workbook)).to.equal(names);
    workbook.getWorksheet('S').pageSetup.printArea = 'A1:B1';
    const after = await namesOf(workbook);
    expect(after).not.to.contain('OFFSET');
    expect(after.match(/Print_Area/g)).to.have.length(1);
  });

  it('moves a name with few cells far apart as it moves any other', () => {
    const names = new DefinedNames();
    ['S!$A$3', 'S!$B$700', 'S!$A$701:$B$702', 'S!$C$1048576'].forEach(place => names.add(place, 'far'));
    const {ranges} = names.getRanges('far');
    expect(ranges).to.deep.equal(['S!$A$3', 'S!$B$700:$B$702', 'S!$A$701:$A$702', 'S!$C$1048576']);
    names.spliceRows('S', 500, 1, 0);
    expect(names.getRanges('far').ranges).to.deep.equal([
      'S!$A$3', 'S!$B$699:$B$701', 'S!$A$700:$A$701', 'S!$C$1048575',
    ]);
    // the new row is a part of what is above and below it, and nothing goes over the end
    names.spliceRows('S', 700, 0, 2);
    expect(names.getRanges('far').ranges).to.deep.equal(['S!$A$3', 'S!$B$699:$B$703', 'S!$A$702:$A$703']);
    names.spliceRows('S', 3, 1, 0);
    expect(names.getRanges('far').ranges).to.deep.equal(['S!$B$698:$B$702', 'S!$A$701:$A$702']);
  });
});
