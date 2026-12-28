// The views that a user made of an .xls ("custom views"), and the ones that each user of a shared
// workbook has. No other program that writes an .xls has them, so they are here as records
const JSZip = require('jszip');
const X = require('./xls-file');
const C = require('./chart-records');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;
const f64 = (...list) => cat(...list.map(X.f64));
const MINE = '1111111122223333444455555555aaaa';
const OTHER = '2222222222223333444455555555bbbb';
const guidOf = hex => Buffer.from(hex, 'hex');
const [ID, OTHER_ID] = ['{11111111-2222-3333-4444-55555555AAAA}', '{22222222-2222-3333-4444-55555555BBBB}'];

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const partsOfFile = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const parts = {};
  await Promise.all(
    Object.keys(zip.files).map(async name => {
      parts[name] = await zip.files[name].async(/\.(xml|rels)$/.test(name) ? 'string' : 'nodebuffer');
    })
  );
  return parts;
};
const partsOf = async workbook => partsOfFile(await workbook.xlsx.writeBuffer());
const save = async (bytes, change = () => {}) => {
  const workbook = await load(bytes);
  change(workbook);
  const parts = await partsOf(workbook);
  const again = await load(await workbook.xlsx.writeBuffer());
  const partsAgain = await partsOf(again);
  return {workbook, parts, again, all: [parts, partsAgain]};
};
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
const attributesOf = tag => Object.fromEntries(Array.from((tag || '').matchAll(/ ([\w:]+)="([^"]*)"/g), ([, name, value]) => [name, value]));
const find = (text, tag) => (new RegExp(`<${tag}[ />][^>]*>`).exec(text) || [])[0];
const SHEET = 'xl/worksheets/sheet1.xml';
// the start of each view, and what is in it
const viewsOf = (parts, name = SHEET) =>
  Array.from(
    ((/<customSheetViews>([^]*)<\/customSheetViews>/.exec(parts[name]) || [])[1] || '').matchAll(/<customSheetView ([^>]*?)(?:\/>|>([^]*?)<\/customSheetView>)/g),
    ([, about, inside = '']) => ({about: attributesOf(` ${about}`), inside})
  );

// MS-XLS 2.4.333
const USUAL = 0x0cf7;
const bookView = (guid, name, {sheet = 1, flags = USUAL, more = 0, minutes = 0xffff, place = [0, 0, 1280, 700], ratio = 600} = {}) =>
  record(0x1a9, u32(0), u16(sheet, 0), guidOf(guid), u32(...place), u16(ratio, flags, 0, more, minutes), X.text16(name));
const SEEN = 0x3c;
const start = (guid, {sheet = 1, scale = 100, color = 64, pane = 3, flags = SEEN, first = [0, 40, 0, 20], split = [0, 0], rest = [0xffff, 0xffff]} = {}) =>
  record(0x1aa, guidOf(guid), u16(sheet, 0), u32(scale), u16(color, 0), u8(pane, 0, 0, 0), u32(flags), u16(...first), f64(...split), u16(...rest));
const END = record(0x1ab, u16(1));
const selection = (pane, row, col, ...ranges) =>
  record(0x1d, u8(pane), u16(row, col, 0, ranges.length), ...ranges.map(([top, bottom, left, right]) => cat(u16(top, bottom), u8(left, right))));
const ids = (...numbers) => record(0x13d, u16(...numbers));
const paper = ({size = 9, scale = 100, flags = 2, header = 0.5, footer = 0.5} = {}) =>
  record(0xa1, u16(size, scale, 1, 1, 1, flags, 600, 600), f64(header, footer), u16(1));
const styles = [X.font('Arial'), X.xf()];
const CELL = X.number(0, 0, 1);
const fileOf = (records, {views = [bookView(MINE, 'Mine')], after = [], more = [], globals = []} = {}) =>
  X.container({Workbook: X.stream({globals: [...styles, ids(1, 2, 3), ...views, ...globals], after, sheets: [{name: 'Sheet1', records: [CELL, ...records]}, ...more]})});
const nameOf = (guid, what, ...area) => {
  const name = Buffer.from(`Z_${guid.slice(1, -1).replace(/-/g, '_')}_.wvu.${what}`);
  const tokens = cat(u8(0x3b), u16(0, ...area));
  return record(0x18, u16(1), u8(0, name.length), u16(tokens.length, 0, 1), u8(0, 0, 0, 0, 0), name, tokens);
};
const OWN = [record(0x1ae, u16(1, 0x401)), record(0x17, u16(1, 0, 0, 0))];

(engine && engine.name === 'rust' ? describe : describe.skip)('the views that a user made of an .xls', () => {
  it('the workbook has a list of them', async () => {
    const views = [
      bookView(MINE, 'Mine & <yours>', {sheet: 7}),
      bookView(OTHER, 'Someone - Personal View', {sheet: 5, flags: 0xe103, more: 1, minutes: 15, place: [-10, 20, 1024, 500], ratio: 906}),
    ];
    const more = [{name: 'Second', records: [CELL]}, {name: 'Third', records: [CELL]}];
    const book = X.stream({globals: [...styles, ids(3, 5, 7), ...views], sheets: [{name: 'Sheet1', records: [CELL]}, ...more]});
    const {workbook, again, all} = await save(X.container({Workbook: book}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    for (const parts of all) {
      const list = Array.from(parts['xl/workbook.xml'].matchAll(/<customWorkbookView [^>]*>/g), ([tag]) => attributesOf(tag));
      expect(list).to.deep.equal([
        {name: 'Mine &amp; &lt;yours&gt;', guid: ID, maximized: '1', windowWidth: '1280', windowHeight: '700', activeSheetId: '3'},
        {
          name: 'Someone - Personal View',
          guid: OTHER_ID,
          autoUpdate: '1',
          mergeInterval: '15',
          changesSavedWin: '1',
          onlySync: '1',
          personalView: '1',
          includePrintSettings: '0',
          includeHiddenRowCol: '0',
          showHorizontalScroll: '0',
          showVerticalScroll: '0',
          showSheetTabs: '0',
          xWindow: '-10',
          yWindow: '20',
          windowWidth: '1024',
          windowHeight: '500',
          tabRatio: '906',
          activeSheetId: '2',
          showComments: 'commNone',
          showObjects: 'placeholders',
        },
      ]);
    }
  });

  it('a sheet says how it looks in each of them', async () => {
    // breaks, formulas, a filter, frozen panes, hidden rows and columns, and where the pages end
    const flags = 0x3 | (1 << 15) | (1 << 16) | (3 << 17) | (1 << 19) | (1 << 21) | (1 << 26); // eslint-disable-line no-bitwise
    const {workbook, again, all} = await save(
      fileOf([
        start(MINE, {scale: 85, color: 10, pane: 0, flags, first: [2, 2, 1, 3], split: [1, 3], rest: [6, 19]}),
        selection(3, 0, 0, [0, 0, 0, 0]),
        selection(0, 20, 7, [20, 20, 7, 7], [0, 65535, 2, 3], [30, 31, 0, 255]),
        END,
        start(OTHER, {scale: 1000}),
        END,
      ], {views: [bookView(MINE, 'Mine'), bookView(OTHER, 'Other')]})
    );
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    // the sheet itself is as it was
    expect(workbook.worksheets[0].views[0]).to.include({state: 'normal', zoomScale: 100, showGridLines: true});
    for (const parts of all) {
      const [mine, other] = viewsOf(parts);
      expect(mine.about).to.deep.equal({
        guid: ID,
        scale: '85',
        colorId: '10',
        showPageBreaks: '1',
        showFormulas: '1',
        showGridLines: '0',
        showRowCol: '0',
        outlineSymbols: '0',
        zeroValues: '0',
        hiddenRows: '1',
        hiddenColumns: '1',
        view: 'pageBreakPreview',
        topLeftCell: 'B3',
      });
      expect(mine.inside).to.match(/^<pane xSplit="1" ySplit="3" topLeftCell="G20" activePane="bottomRight" state="frozen"\/><selection pane="bottomRight" activeCell="H21" sqref="H21 C1:D1048576 A31:XFD32"\/><pageMargins /);
      expect(other).to.deep.equal({
        about: {guid: OTHER_ID, scale: '400'},
        inside: '<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>',
      });
    }
  });

  it('a sheet can be hidden in one of them', async () => {
    const guids = [MINE, OTHER, '33333333222233334444555555550000'];
    const records = guids.flatMap((guid, i) => [start(guid, {flags: SEEN + i * (1 << 22)}), END]); // eslint-disable-line no-bitwise
    const {workbook, all} = await save(fileOf(records, {views: guids.map(guid => bookView(guid, guid))}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(workbook.worksheets[0].state).to.equal('visible');
    for (const parts of all) expect(viewsOf(parts).map(({about}) => about.state)).to.deep.equal([undefined, 'hidden', 'veryHidden']);
  });

  it('panes that are only split are in columns and rows too', async () => {
    const panesOf = async options => {
      const {parts} = await save(fileOf([start(MINE, options), END]));
      return attributesOf(find(viewsOf(parts)[0].inside, 'pane'));
    };
    const [V, H, FROZEN] = [1 << 17, 1 << 18, 1 << 15]; // eslint-disable-line no-bitwise
    expect(await panesOf({flags: SEEN + H, split: [0, 10.5], rest: [0xffff, 16], pane: 2})).to.deep.equal({ySplit: '10.5', topLeftCell: 'A17', activePane: 'bottomLeft'});
    expect(await panesOf({flags: SEEN + V + FROZEN, split: [2, 0], rest: [4, 0xffff], pane: 1})).to.deep.equal({
      xSplit: '2',
      topLeftCell: 'E1',
      activePane: 'topRight',
      state: 'frozenSplit',
    });
    // no lines, or no size
    expect(await panesOf({flags: SEEN + FROZEN, split: [2, 3]})).to.deep.equal({});
    expect(await panesOf({flags: SEEN + V, split: [0, 3]})).to.deep.equal({});
    expect(await panesOf({flags: SEEN + V, split: [NaN, 3]})).to.deep.equal({});
  });

  it('a view has a paper of its own, with its printer, and the sheet keeps the other one', async () => {
    const printer = Buffer.alloc(320, 7);
    u16(0x401, 0x600, 220, 100).copy(printer, 64);
    const texts = ['', '', 'first', ''].map(text => (text ? X.text16(text) : u8()));
    const pages = guid => record(0x89c, u16(0x89c, 0, 0, 0, 0, 0), guidOf(guid), u16(2 + 4, 0, 0, 5, 0), ...texts);
    // centered, with the names of rows and columns, and on one page
    const flags = SEEN + 0x40 + 0x100 + 0x400;
    const {workbook, again, all} = await save(
      fileOf([
        record(0x14, X.text16('&LSheet')),
        paper(),
        start(MINE, {flags}),
        record(0x1b, u16(1, 12, 0, 255)),
        record(0x1a, u16(2, 3, 0, 65535, 6, 0, 65535)),
        record(0x14, X.text16('&LView\n&P')),
        record(0x84, u16(1)),
        record(0x26, f64(0.25)),
        record(0x4d, u16(0), printer),
        paper({size: 8, scale: 70, flags: 0, header: 0.1}),
        pages(MINE),
        END,
      ])
    );
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    const [sheet] = workbook.worksheets;
    expect(sheet.headerFooter.oddHeader).to.equal('&LSheet');
    expect(sheet.pageSetup).to.include({paperSize: 9, scale: 100, orientation: 'portrait', horizontalCentered: false});
    expect(sheet.pageSetup.margins).to.include({left: 0.75, header: 0.5});
    for (const parts of all) {
      const [{about, inside}] = viewsOf(parts);
      expect(about).to.deep.equal({guid: ID, fitToPage: '1'});
      expect(inside).to.match(/^<rowBreaks count="1" manualBreakCount="1"><brk id="12" max="16383" man="1"\/><\/rowBreaks><colBreaks count="2" manualBreakCount="2"><brk id="3" [^>]*><brk id="6" [^>]*><\/colBreaks><pageMargins left="0.25"[^>]* header="0.1" footer="0.5"\/><printOptions headings="1" horizontalCentered="1" verticalCentered="1"\/><pageSetup /);
      const {'r:id': id, ...setup} = attributesOf(find(inside, 'pageSetup'));
      expect(setup).to.include({paperSize: '8', scale: '70', orientation: 'landscape'});
      const [, target] = new RegExp(`Id="${id}"[^>]*Target="\\.\\.([^"]*)"`).exec(parts['xl/worksheets/_rels/sheet1.xml.rels']);
      expect(parts[`xl${target}`].equals(printer)).to.equal(true);
      expect(inside).to.contain('<headerFooter differentFirst="1" alignWithMargins="0"><oddHeader>&amp;LView\n&amp;P</oddHeader><firstHeader>first</firstHeader></headerFooter>');
    }
  });

  it('its printer is not a picture of the sheet', async () => {
    const printer = Buffer.alloc(320, 7);
    u16(0x401, 0x600, 220, 100).copy(printer, 64);
    const PNG = Buffer.from('89504e470d0a1a0a', 'hex');
    const globals = [X.pictures([{kind: 0xf01e, instance: 0x6e0, data: cat(Buffer.alloc(16), u8(255), PNG)}])];
    const picture = X.drawing([{props: [[260, 1]], flags: 0xa00, anchor: [2, 1, 0, 2, 0, 3, 0, 6, 0], object: X.object(8, 1)}]);
    // the second printer has no place
    const own = [record(0x4d, u16(0), printer), record(0x4d, u16(0), printer.map(byte => byte)), paper()];
    const {workbook, again, all} = await save(fileOf([picture, start(MINE), ...own, END], {globals}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    expect(workbook.model.media.map(({extension}) => extension)).to.deep.equal(['png']);
    expect(workbook.worksheets[0].getImages()).to.have.length(1);
    for (const parts of all) {
      expect(Object.keys(parts).filter(name => /\.(bin|png)$/.test(name))).to.have.members([
        'xl/media/image1.png',
        'xl/printerSettings/printerSettings1.bin',
      ]);
    }
  });

  it('a view has a filter of its own, at the place that its name says', async () => {
    const flags = SEEN + 0x2000 + 0x4000;
    const number = cat(u8(4, 4), f64(5));
    const records = [
      start(MINE, {flags}),
      record(0x9d, u16(3)),
      record(0x9e, u16(1, 0), number, Buffer.alloc(10)),
      END,
    ];
    const {workbook, again, all} = await save(fileOf(records, {after: [...OWN, nameOf(ID, 'FilterData', 2, 9, 0, 2)]}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    expect(workbook.worksheets[0].autoFilter).to.not.be.ok();
    for (const parts of all) {
      const [{about, inside}] = viewsOf(parts);
      expect(about).to.deep.equal({guid: ID, filter: '1', showAutoFilter: '1'});
      expect(inside).to.match(/<autoFilter ref="A3:C10"><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="5"\/><\/customFilters><\/filterColumn><\/autoFilter>$/);
      expect(parts['xl/workbook.xml']).to.contain('name="Z_11111111_2222_3333_4444_55555555AAAA_.wvu.FilterData" localSheetId="0" hidden="1"');
    }
    // only the arrows
    const arrows = await save(fileOf([records[0], records[1], END], {after: [...OWN, nameOf(ID, 'FilterData', 2, 9, 0, 2)]}));
    expect(warningsOf(arrows.workbook)).to.deep.equal([]);
    expect(viewsOf(arrows.parts)[0].inside).to.match(/<autoFilter ref="A3:C10"\/>$/);
    // nobody knows where it is
    const lost = await save(fileOf(records));
    expect(warningsOf(lost.workbook)).to.deep.equal([['customViews', 1]]);
    expect(viewsOf(lost.parts)[0]).to.have.deep.property('about', {guid: ID});
    expect(lost.parts[SHEET]).to.not.contain('autoFilter');
  });

  it('a chart in its own sheet has them too', async () => {
    // hidden, and as big as the window
    const flags = 0x40400000;
    const chart = C.chart({groups: [C.group(0x1017, u16(0, 150, 0))]});
    const more = [{name: 'Chart', kind: 2, bof: 0x20, records: [...chart, start(MINE, {sheet: 2, scale: 90, flags}), record(0x15, X.text16('&CView')), record(0x26, f64(2)), END]}];
    const {workbook, again, all} = await save(fileOf([start(MINE), END], {views: [bookView(MINE, 'Mine', {sheet: 2})], more}));
    expect(warningsOf(workbook).filter(([feature]) => feature !== 'chartParts')).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    for (const parts of all) {
      const [{about, inside}] = viewsOf(parts, 'xl/chartsheets/sheet1.xml');
      expect(about).to.deep.equal({guid: ID, scale: '90', state: 'hidden', zoomToFit: '1'});
      expect(inside).to.match(/^<pageMargins left="2"[^>]*><headerFooter><oddFooter>&amp;CView<\/oddFooter><\/headerFooter>$/);
      expect(attributesOf(find(parts['xl/workbook.xml'], 'customWorkbookView')).activeSheetId).to.equal('2');
      expect(parts['xl/workbook.xml']).to.match(/<sheet sheetId="2" name="Chart"/);
    }
  });

  it('a sheet with macros of Excel 4.0 and a dialog have them too, if the new file can have those sheets', async () => {
    const views = [bookView(MINE, 'Mine', {sheet: 2}), bookView(OTHER, 'Other', {sheet: 3})];
    const inside = scale => [start(MINE, {scale}), record(0x14, X.text16('&CView')), END];
    const more = [
      {name: 'Macro1', kind: 1, bof: 0x40, records: [CELL, ...inside(90)]},
      {name: 'Dialog1', records: [record(0x81, u16(0x4d1)), ...inside(80)]},
    ];
    const workbook = await load(fileOf([start(MINE), END], {views, more}));
    expect(warningsOf(workbook).filter(([feature]) => feature === 'customViews')).to.deep.equal([]);
    const partsAs = async options => partsOfFile(await workbook.xlsx.writeBuffer(options));
    const firstOf = parts => {
      const text = parts['xl/workbook.xml'];
      const names = Object.fromEntries(Array.from(text.matchAll(/<sheet [^>]*>/g), ([tag]) => [attributesOf(tag).sheetId, attributesOf(tag).name]));
      return Array.from(text.matchAll(/<customWorkbookView [^>]*>/g), ([tag]) => names[attributesOf(tag).activeSheetId]);
    };
    const parts = await partsAs({macros: true});
    expect(firstOf(parts)).to.deep.equal(['Macro1', 'Dialog1']);
    for (const [name, scale] of [['macrosheets/sheet1', '90'], ['dialogsheets/sheet2', '80']]) {
      const [view] = viewsOf(parts, `xl/${name}.xml`);
      expect(view.about).to.include({guid: ID, scale});
      expect(view.inside).to.include('&amp;CView');
    }
    const plain = await partsAs();
    expect(firstOf(plain)).to.deep.equal(['Sheet1', 'Sheet1']);
    expect(viewsOf(plain)).to.have.length(1);
  });

  it('a header that is damaged is a warning, and the rest of the view is there', async () => {
    const {workbook, parts} = await save(fileOf([start(MINE), record(0x14, u16(9), u8(0), Buffer.from('ab')), record(0x26, f64(3)), END]));
    expect(warningsOf(workbook)).to.deep.equal([['headers', 1]]);
    expect(viewsOf(parts)[0].inside).to.contain('left="3"');
  });

  it('the first sheet of a view is the same one after others come and go', async () => {
    const chart = C.chart({groups: [C.group(0x1017, u16(0, 150, 0))]});
    const more = [{name: 'Second', records: [CELL]}, {name: 'Chart', kind: 2, bof: 0x20, records: chart}];
    const views = [bookView(MINE, 'Mine', {sheet: 3}), bookView(OTHER, 'Other', {sheet: 2})];
    const bytes = fileOf([], {views, more});
    const placesOf = parts => {
      const text = parts['xl/workbook.xml'];
      const sheets = Array.from(text.matchAll(/<sheet [^>]*>/g), ([tag]) => attributesOf(tag));
      expect(new Set(sheets.map(({sheetId}) => sheetId)).size).to.equal(sheets.length);
      const nameById = Object.fromEntries(sheets.map(({sheetId, name}) => [sheetId, name]));
      return Array.from(text.matchAll(/<customWorkbookView [^>]*>/g), ([tag]) => nameById[attributesOf(tag).activeSheetId]);
    };
    const changes = [
      [() => {}, ['Chart', 'Second']],
      [workbook => workbook.addWorksheet('New'), ['Chart', 'Second']],
      [workbook => workbook.removeWorksheet('Sheet1'), ['Chart', 'Second']],
      [workbook => workbook.removeWorksheet('Second'), ['Chart', 'Sheet1']],
    ];
    for (const [change, names] of changes) {
      const {all} = await save(bytes, change);
      for (const parts of all) expect(placesOf(parts)).to.deep.equal(names);
    }
  });

  it('says what it does not know, and changes nothing else', async () => {
    const lostIn = async (records, options) => {
      const {workbook, parts, again} = await save(fileOf(records, options));
      expect(workbook.worksheets[0].getCell('A1').value).to.equal(1);
      expect(warningsOf(again)).to.deep.equal([]);
      return {lost: warningsOf(workbook), count: viewsOf(parts).length};
    };
    // of a view that the workbook does not have, or twice of the same one
    expect(await lostIn([start(OTHER), END])).to.deep.equal({lost: [['customViews', 1]], count: 0});
    expect(await lostIn([start(MINE), END, start(MINE), END])).to.deep.equal({lost: [['customViews', 1]], count: 1});
    expect(await lostIn([], {views: [bookView(MINE, 'a'), bookView(MINE, 'b')]})).to.deep.equal({lost: [['customViews', 1]], count: 0});
    // a picture in the header, and what a Mac says of its printer
    expect(await lostIn([start(MINE), record(0x866, Buffer.alloc(40)), END])).to.deep.equal({lost: [['customViews', 1]], count: 1});
    expect(await lostIn([start(MINE), record(0x4d, u16(1), Buffer.alloc(40)), END])).to.deep.equal({lost: [['printerSettings', 1]], count: 1});
    // without its end
    expect(await lostIn([start(MINE), record(0x26, f64(3))])).to.deep.equal({lost: [['customViews', 1]], count: 1});
    expect(await lostIn([start(MINE), start(MINE), END])).to.deep.equal({lost: [['customViews', 2]], count: 1});
    // without a part of its start
    expect(await lostIn([start(MINE).subarray(0, 40)].map(bytes => cat(bytes.subarray(0, 2), u16(36), bytes.subarray(4))))).to.deep.equal({lost: [['customViews', 1]], count: 0});
    const {workbook, parts} = await save(fileOf([], {views: [record(0x1a9, Buffer.alloc(30))]}));
    expect(warningsOf(workbook)).to.deep.equal([['customViews', 1]]);
    expect(parts['xl/workbook.xml']).to.not.contain('customWorkbookView');
  });

  it('a view without its end does not take the rest of the sheet', async () => {
    const link = cat(u16(0, 0, 0, 0), Buffer.alloc(16), u32(2, 8, 4), Buffer.from('A1\0\0', 'utf16le'));
    const broken = record(0x1aa, Buffer.alloc(36));
    for (const first of [start(MINE), broken]) {
      const {workbook, parts} = await save(fileOf([first, record(0x26, f64(3)), record(0x1b8, link)]));
      expect(warningsOf(workbook)).to.deep.equal([['customViews', 1]]);
      expect(workbook.worksheets[0].pageSetup.margins.left).to.equal(0.75);
      expect(parts[SHEET]).to.contain('<hyperlink ref="A1"');
    }
  });

  it('follows the rows and the name of the sheet, and stays out with ignoreNodes', async () => {
    const bytes = fileOf([start(MINE, {first: [4, 9, 0, 3]}), selection(3, 5, 1, [5, 6, 1, 1]), END]);
    const {all} = await save(bytes, ({worksheets: [sheet]}) => {
      sheet.spliceRows(1, 0, [], []);
      sheet.name = 'New';
    });
    for (const parts of all) {
      const [{about, inside}] = viewsOf(parts);
      expect(about.topLeftCell).to.equal('A7');
      expect(attributesOf(find(inside, 'selection'))).to.deep.equal({activeCell: 'B8', sqref: 'B8:B9'});
    }
    const workbook = await load(bytes, {ignoreNodes: ['customSheetViews']});
    const parts = await partsOf(workbook);
    expect(viewsOf(parts)).to.deep.equal([]);
    expect(parts['xl/workbook.xml']).to.not.contain('customWorkbookView');
    expect(warningsOf(workbook)).to.deep.equal([]);
  });

  it('thousands of them, or one that says the same again and again, do not take all the memory', async () => {
    const text = record(0x14, X.text16('x'.repeat(4000)));
    const errorOf = async records => {
      try {
        await load(fileOf(records));
      } catch (error) {
        return error.message;
      }
      return undefined;
    };
    expect(await errorOf([start(MINE), ...Array(400).fill(text), END])).to.match(/again and again/);
    const {OXCEL_MAX_UNPACKED_MB: before} = process.env;
    process.env.OXCEL_MAX_UNPACKED_MB = '16';
    try {
      const pair = cat(start(MINE), END);
      expect(await errorOf(Array(100).fill(pair))).to.equal(undefined);
      expect(await errorOf([Buffer.concat(Array(8000).fill(pair))])).to.match(/OXCEL_MAX_UNPACKED_MB changes the limit/);
    } finally {
      if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
      else process.env.OXCEL_MAX_UNPACKED_MB = before;
    }
  });
});
