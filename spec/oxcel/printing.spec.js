// What a sheet says about how to print it: areas, titles, headers, page breaks.
const {check} = require('./package');
const {load, patchFile, streamed} = require('./patch-file');

const ExcelJS = verquire('exceljs');

const create = (options, name = 'S') => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(name, options);
  ws.addRow([1]);
  return {wb, ws};
};

const write = async wb => check(await wb.xlsx.writeBuffer());

const namesOf = file =>
  [...file.text('xl/workbook.xml').matchAll(/<definedName name="([^"]*)" localSheetId="(\d+)"[^>]*>([^<]*)</g)]
    .map(([, name, sheet, text]) => [name, +sheet, text.replace(/&apos;/g, "'")]);

describe('the print area', () => {
  // [what the user says, what the file has, what is read]
  const AREAS = [
    ['A1:C9', '$A$1:$C$9', 'A1:C9'],
    ['A1:B2&&D1:E2&&G1:G9', '$A$1:$B$2,$D$1:$E$2,$G$1:$G$9', 'A1:B2&&D1:E2&&G1:G9'],
    ['A1:B2, D1:E2', '$A$1:$B$2,$D$1:$E$2', 'A1:B2&&D1:E2'],
    ['A:B', '$A:$B', 'A:B'],
    ['1:5', '$1:$5', '1:5'],
    ['B2', '$B$2', 'B2'],
    ['$A$1:$xfd$1048576', '$A$1:$XFD$1048576', 'A1:XFD1048576'],
    ['A1:undefined', undefined, undefined],
  ];

  ['S', "It's & 100%"].forEach(name => {
    it(`is one name for each sheet, called ${name}`, async () => {
      for (const [area, inFile, read] of AREAS) {
        const {wb, ws} = create({}, name);
        ws.pageSetup.printArea = area;
        const fromStream = await streamed(stream => stream.addWorksheet(name, {pageSetup: {printArea: area}}).addRow([1]).commit());
        for (const file of [await write(wb), await check(fromStream)]) {
          const quoted = `'${name.replace(/'/g, "''").replace('&', '&amp;')}'!`;
          const text = inFile && inFile.split(',').map(range => quoted + range).join(',');
          expect(namesOf(file), area).to.deep.equal(text ? [['_xlnm.Print_Area', 0, text]] : []);
        }
        const again = await load(await wb.xlsx.writeBuffer());
        expect(again.worksheets[0].pageSetup.printArea, area).to.equal(read);
        expect((await write(again)).text('xl/workbook.xml')).to.equal((await write(wb)).text('xl/workbook.xml'));
      }
    });
  });

  it('of a file can be anything', async () => {
    const {wb} = create();
    const buffer = await wb.xlsx.writeBuffer();
    const read = async (...texts) => {
      const names = texts.map(text => `<definedName name="_xlnm.Print_Area" localSheetId="0">${text}</definedName>`);
      const loaded = await load(
        await patchFile(buffer, {'xl/workbook.xml': xml => xml.replace('</sheets>', `</sheets><definedNames>${names.join('')}</definedNames>`)})
      );
      expect(loaded.definedNames.model.filter(({formula}) => !formula)).to.deep.equal([]);
      await write(loaded);
      return loaded.worksheets[0].pageSetup.printArea;
    };
    expect(await read('')).to.equal(undefined);
    expect(await read(',')).to.equal(undefined);
    expect(await read('S!#REF!')).to.equal(undefined);
    expect(await read('Area1')).to.equal(undefined);
    expect(await read('OFFSET(S!$A$1,0,0,5,5)')).to.equal(undefined);
    expect(await read('S!$A$1:$B$2,S!#REF!')).to.equal('A1:B2');
    expect(await read("'S'!$A:$B,'S'!$1:$1")).to.equal('A:B&&1:1');
    // ExcelJS writes one for each area
    expect(await read('S!$A1:$B2', 'S!$D1:$E2')).to.equal('A1:B2&&D1:E2');
    expect(await read(`S!${'$A'.repeat(1e5)}`)).to.equal(undefined);
  });

  it('is there with the titles', async () => {
    const {wb, ws} = create({}, "It's");
    ws.pageSetup.printTitlesRow = '1:2';
    ws.pageSetup.printTitlesColumn = 'A';
    ws.pageSetup.printArea = 'A1:C9';
    const file = await write(wb);
    expect(namesOf(file)).to.deep.equal([
      ['_xlnm.Print_Area', 0, "'It''s'!$A$1:$C$9"],
      ['_xlnm.Print_Titles', 0, "'It''s'!$A:$A,'It''s'!$1:$2"],
    ]);
    const {pageSetup} = (await load(await wb.xlsx.writeBuffer())).worksheets[0];
    expect(pageSetup.printTitlesRow).to.equal('1:2');
    expect(pageSetup.printTitlesColumn).to.equal('A:A');
  });
});

describe('the properties of a sheet', () => {
  it('are in the order of the format', async () => {
    const options = {
      properties: {tabColor: {argb: 'FFFF0000'}, outlineProperties: {summaryBelow: false, summaryRight: false}},
      pageSetup: {fitToPage: true, fitToHeight: 0},
    };
    const fromStream = await streamed(wb => wb.addWorksheet('S', options).addRow([1]).commit());
    for (const file of [await write(create(options).wb), await check(fromStream)]) {
      const [xml] = /<sheetPr>.*<\/sheetPr>/.exec(file.text('xl/worksheets/sheet1.xml'));
      expect(xml.match(/<\w+(?=[ />])/g)).to.deep.equal(['<sheetPr', '<tabColor', '<outlinePr', '<pageSetUpPr']);
    }
  });
});

const SHEET = 'xl/worksheets/sheet1.xml';

describe('headers and footers', () => {
  it('can be set on a sheet of a file that has none', async () => {
    const {wb} = create();
    const again = await load(await wb.xlsx.writeBuffer());
    const [ws] = again.worksheets;
    ws.headerFooter.oddFooter = 'Page &P of &N';
    expect((await write(again)).text(SHEET)).to.include('<headerFooter><oddFooter>Page &amp;P of &amp;N</oddFooter></headerFooter>');
  });

  it('for the first page and the even pages are there when addWorksheet gets them', async () => {
    const attributes = async headerFooter => {
      const {wb} = create({headerFooter});
      const fromStream = await streamed(stream => stream.addWorksheet('S', {headerFooter}).addRow([1]).commit());
      const found = [await write(wb), await check(fromStream)].map(({text}) => /<headerFooter([^>]*)>/.exec(text(SHEET))[1].trim());
      expect(found[0]).to.equal(found[1]);
      return found[0];
    };
    expect(await attributes({firstHeader: 'x', firstFooter: 'y'})).to.equal('differentFirst="1"');
    expect(await attributes({firstFooter: 'y', evenFooter: 'z'})).to.equal('differentFirst="1" differentOddEven="1"');
    expect(await attributes({evenHeader: 'z', oddHeader: 'w'})).to.equal('differentOddEven="1"');
    expect(await attributes({oddHeader: 'w'})).to.equal('');
    // the user knows better
    expect(await attributes({firstHeader: 'x', differentFirst: false})).to.equal('');
  });

  it('are the same after load and write', async () => {
    const {wb} = create({headerFooter: {oddHeader: 'x'}});
    const text = `A &amp;&amp; B &lt; ${'c'.repeat(3000)}&#233;`;
    const buffer = await patchFile(await wb.xlsx.writeBuffer(), {
      [SHEET]: xml =>
        xml.replace(/<headerFooter>.*<\/headerFooter>/, `<headerFooter differentFirst="true" scaleWithDoc="0" alignWithMargins="0"><oddHeader>${text}</oddHeader><firstHeader>f</firstHeader></headerFooter>`),
    });
    const again = await load(buffer);
    expect(again.worksheets[0].headerFooter.differentFirst).to.equal(true);
    const xml = (await write(again)).text(SHEET);
    expect(xml).to.include('<headerFooter differentFirst="1" scaleWithDoc="0" alignWithMargins="0"><oddHeader>');
    expect(xml).to.include(`${text.replace('&#233;', 'é')}</oddHeader><firstHeader>f</firstHeader>`);
  });
});

describe('page breaks', () => {
  it('are the same after load and write', async () => {
    const {wb, ws} = create();
    for (let i = 2; i < 30; i++) ws.addRow([i]);
    ws.getRow(5).addPageBreak();
    ws.getRow(9).addPageBreak(2, 4);
    const {rowBreaks} = ws;
    const file = await write(wb);
    const again = await load(await wb.xlsx.writeBuffer());
    expect(again.worksheets[0].rowBreaks).to.deep.equal(rowBreaks);
    again.worksheets[0].getRow(12).addPageBreak();
    const xml = (await write(again)).text(SHEET);
    const breaks = '<rowBreaks count="2" manualBreakCount="2"><brk id="5" max="16838" man="1"/><brk id="9" max="3" man="1" min="1"/></rowBreaks>';
    expect(file.text(SHEET)).to.include(breaks);
    expect(xml).to.include('<rowBreaks count="3" manualBreakCount="3">');
    // a model has them too
    const copy = new ExcelJS.Workbook();
    copy.model = wb.model;
    expect((await write(copy)).text(SHEET)).to.include(breaks);
  });

  it('of columns are kept, and those that Excel made are not manual', async () => {
    const {wb, ws} = create();
    ws.getRow(1).addPageBreak();
    const rows = '<rowBreaks count="2" manualBreakCount="1"><brk id="1" max="16383" man="1"/><brk id="7" max="16383"/></rowBreaks>';
    const columns = '<colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1" min="2"/></colBreaks>';
    const buffer = await patchFile(await wb.xlsx.writeBuffer(), {
      [SHEET]: xml => xml.replace(/<rowBreaks.*<\/rowBreaks>/, rows.replace('"16383"/><', '"16383" man="0"/><') + columns),
    });
    const xml = (await write(await load(buffer))).text(SHEET);
    expect(xml).to.include(rows + columns);
  });

  it('of a file do not come back when the user takes them away', async () => {
    const {wb, ws} = create();
    ws.getRow(1).addPageBreak();
    const again = await load(await wb.xlsx.writeBuffer());
    expect(again.worksheets[0].rowBreaks).to.have.length(1);
    again.worksheets[0].rowBreaks = [];
    expect((await write(again)).text(SHEET)).to.not.include('rowBreaks');
  });

  it('that make no sense are left out', async () => {
    const {wb, ws} = create();
    ws.getRow(1).addPageBreak();
    const buffer = await patchFile(await wb.xlsx.writeBuffer(), {
      [SHEET]: xml => xml.replace(/<brk.*?>/, '<brk/><brk id="x" man="1"/><brk id="2" min="-1" max="zz" man="true"/>'),
    });
    expect((await load(buffer)).worksheets[0].rowBreaks).to.deep.equal([{id: 2, man: 1}]);
  });
});

describe('the page setup of a file', () => {
  const read = async setup =>
    load(await patchFile(await create().wb.xlsx.writeBuffer(), {[SHEET]: xml => xml.replace(/<pageSetup [^>]*>/, setup)}));
  const setupOf = async wb => ((await write(wb)).text(SHEET).match(/<pageSetup[^>]*>/) || [''])[0];

  it('gets nothing that was not there', async () => {
    for (const setup of [
      '',
      '<pageSetup paperSize="9"/>',
      '<pageSetup orientation="landscape"/>',
      '<pageSetup paperSize="9" orientation="portrait" scale="100" copies="1"/>',
      // only the number, and it is not in use
      '<pageSetup firstPageNumber="5"/>',
      '<pageSetup firstPageNumber="5" useFirstPageNumber="0"/>',
      '<pageSetup firstPageNumber="0" useFirstPageNumber="1"/>',
      '<pageSetup blackAndWhite="false" draft="true" cellComments="asDisplayed" errors="displayed"/>',
    ]) {
      const wb = await read(setup);
      expect(await setupOf(wb)).to.equal(setup);
      // in another sheet too
      const other = new ExcelJS.Workbook();
      other.addWorksheet('S').model = wb.worksheets[0].model;
      expect(await setupOf(other)).to.equal(setup);
    }
  });

  it('can be read as before, and changed', async () => {
    const wb = await read('<pageSetup paperSize="9" draft="true"/>');
    const {pageSetup} = wb.worksheets[0];
    expect(pageSetup).to.include({scale: 100, copies: 1, firstPageNumber: 1, useFirstPageNumber: false, orientation: 'portrait', draft: true});
    Object.assign(pageSetup, {paperSize: 8, scale: 50, firstPageNumber: 3, draft: false});
    expect(await setupOf(wb)).to.equal('<pageSetup paperSize="8" scale="50" firstPageNumber="3" useFirstPageNumber="1"/>');
    Object.assign(pageSetup, {firstPageNumber: undefined, scale: 100});
    expect(await setupOf(wb)).to.equal('<pageSetup paperSize="8"/>');
  });

  it('numbers the pages from the number that a new sheet says', async () => {
    const setup = async pageSetup => setupOf(create({pageSetup}).wb);
    expect(await setup({firstPageNumber: 1})).to.include(' firstPageNumber="1" useFirstPageNumber="1"');
    expect(await setup({firstPageNumber: 0})).to.include(' firstPageNumber="0" useFirstPageNumber="1"');
    expect(await setup({firstPageNumber: 7, useFirstPageNumber: false})).not.to.include('useFirst');
    expect(await setup({cellComments: 'asDisplayed'})).to.include(' cellComments="asDisplayed"');
  });
});

describe('the lock of a sheet', () => {
  const read = async (protection, more = '') =>
    load(
      await patchFile(await create().wb.xlsx.writeBuffer(), {
        [SHEET]: xml => xml.replace('</sheetData>', `</sheetData>${protection}`).replace('<pageMargins', `${more}<pageMargins`),
      })
    );
  const lockOf = async wb => ((await write(wb)).text(SHEET).match(/<sheetProtection[^>]*>/) || [''])[0];

  it('keeps an old password', async () => {
    const lock = '<sheetProtection sheet="1" password="C6EC" objects="1" scenarios="1"/>';
    const wb = await read(lock);
    const [ws] = wb.worksheets;
    expect(await lockOf(wb)).to.equal(lock);
    await ws.protect('new', {spinCount: 1});
    expect(await lockOf(wb)).to.include('algorithmName="SHA-512"');
    expect(await lockOf(wb)).not.to.include('password');
    ws.unprotect();
    expect(await lockOf(wb)).to.equal('');
  });
});

describe('yes and no in a file', () => {
  it('can be `true` and `false`, as in files of LibreOffice', async () => {
    const {wb, ws} = create({
      properties: {},
      pageSetup: {fitToPage: true, showGridLines: true, horizontalCentered: true, blackAndWhite: true},
      views: [{state: 'normal', rightToLeft: true, showGridLines: false, showRowColHeaders: false}],
    });
    wb.properties.date1904 = true;
    ws.getCell('A2').value = new Date(Date.UTC(2020, 1, 1));
    ws.getCell('A1').protection = {locked: false, hidden: true};
    ws.sheetProtection = {sheet: true, sort: true, objects: false, scenarios: false, selectLockedCells: false};
    const buffer = await wb.xlsx.writeBuffer();

    const words = names => xml =>
      xml.replace(new RegExp(` (${names})="([01])"`, 'g'), (all, name, value) => ` ${name}="${value === '1'}"`);
    const changed = await patchFile(buffer, {
      'xl/workbook.xml': words('date1904'),
      'xl/styles.xml': words('locked|hidden'),
      'xl/worksheets/sheet1.xml': words(
        'sheet|sort|objects|scenarios|selectLockedCells|fitToPage|gridLines|horizontalCentered|blackAndWhite|rightToLeft|showGridLines|showRowColHeaders'
      ),
    });
    expect((await check(changed)).text('xl/worksheets/sheet1.xml').match(/="(true|false)"/g)).to.have.length(12);
    const again = await write(await load(changed));
    const same = await write(await load(buffer));
    ['xl/workbook.xml', 'xl/styles.xml', 'xl/worksheets/sheet1.xml'].forEach(name => {
      expect(again.text(name).replace(/ (blackAndWhite)="true"/, ' $1="1"')).to.equal(same.text(name));
    });
    expect(again.text('xl/workbook.xml')).to.include(' date1904="1"');
    expect(again.text('xl/styles.xml')).to.include('<protection locked="0" hidden="1"/>');
    expect(again.text('xl/worksheets/sheet1.xml')).to.include(
      '<sheetProtection sheet="1" selectLockedCells="1" sort="0" objects="1" scenarios="1"/>'
    );
  });
});
