// What an .xls has besides its cells and drawings: about the file, its printer, its styles and its texts.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;

const {NAMED} = verquire('doc/cell');

const DATA = path.join(__dirname, 'data/xls');
const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const partsOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const parts = {};
  for (const name of Object.keys(zip.files)) {
    if (/\.(xml|rels|vml)$/.test(name)) parts[name] = await zip.file(name).async('string');
  }
  return parts;
};
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
const GLOBALS = [X.font('Arial'), X.xf()];
const CELL = X.number(0, 0, 1);

(engine && engine.name === 'rust' ? describe : describe.skip)('what an .xls has about its file', () => {
  it('a workbook in a document of another program shows the same cells', async () => {
    const book = range => load(X.file([CELL], {globals: [...GLOBALS, record(0xde, u16(0x0fe0), range)]}));
    const workbook = await book(cat(u16(1, 48), u8(0, 16)));
    expect(workbook.warnings).to.deep.equal([]);
    expect((await partsOf(workbook))['xl/workbook.xml']).to.include('<oleSize ref="A2:Q49"/>');
    // the wrong way around, and cut
    for (const range of [cat(u16(48, 1), u8(0, 16)), u16(1)]) {
      expect((await partsOf(await book(range)))['xl/workbook.xml']).not.to.include('oleSize');
    }
  });

  it('a shared workbook, a template and a web page have a warning', async () => {
    const globals = [...GLOBALS, record(0x60), record(0x80b, u16(0x80b), Buffer.alloc(10))];
    const Workbook = X.stream({globals, sheets: [{name: 'Sheet1', records: [CELL]}]});
    const workbook = await load(X.container({Workbook, 'Revision Log': u32(0), 'User Names': u32(0)}));
    expect(warningsOf(workbook)).to.deep.equal([['template', 1], ['webOptions', 1], ['sharedWorkbook', 1]]);
    expect(workbook.worksheets[0].getCell('A1').value).to.equal(1);
    workbook.warnings.forEach(({message}) => expect(message).to.be.a('string'));
  });

  describe('its styles with a name', () => {
    // the name of the style of each cell
    const stylesOf = async bytes => {
      const workbook = await load(bytes);
      const {xfs, names} = workbook.model.fileStyles;
      const cells = {};
      workbook.eachSheet(sheet =>
        sheet.eachRow(row =>
          row.eachCell(cell => {
            const named = cell.style[NAMED];
            const id = named ? xfs.indexOf(named.xf) : 0;
            cells[cell.address] = names.find(({xfId}) => Number(xfId) === id).name;
          })
        )
      );
      return {workbook, cells, names: names.map(({name, builtinId}) => [name, builtinId && Number(builtinId)])};
    };

    it('are those of the same file as an .xlsx, also after it is saved', async () => {
      const [old, twin] = await Promise.all(['xls', 'xlsx'].map(end => stylesOf(fs.readFileSync(path.join(DATA, `names.${end}`)))));
      expect(old.workbook.warnings).to.deep.equal([]);
      const again = await stylesOf(await old.workbook.xlsx.writeBuffer());
      const byName = list => list.slice().sort(([a], [b]) => (a < b ? -1 : 1));
      for (const {cells, names} of [old, again]) {
        expect(cells).to.deep.equal({A1: 'Normal', B1: 'Total geral', C1: 'Aviso ç', A2: 'Total geral'});
        expect(cells).to.deep.equal(twin.cells);
        expect(byName(names)).to.deep.equal(byName(twin.names));
      }
      expect(again.workbook.getWorksheet('Names').getCell('A2').font.color.argb).to.equal('FF0000FF');
    });

    const parent = (id, more) => X.xf({...more, flags: 1 | (id << 4)});
    const look = (used, more) => {
      const bytes = X.xf({...more, flags: 0xfff5});
      bytes[4 + 9] = used << 2;
      return bytes;
    };
    const style = (format, name) => record(0x293, u16(format), X.text16(name));
    const builtIn = (format, id, level = 255) => record(0x293, u16(format | 0x8000), u8(id, level));
    const more = (flags, id, level = 255) => record(0x892, u16(0x892), Buffer.alloc(10), u8(flags, 1, id, level), u16(0));
    const save = async globals => {
      const records = [0, 1, 2, 3].map(col => X.number(0, col, col, col + 5));
      const workbook = await load(X.file(records, {globals: [X.font('Arial'), X.font('Arial', {weight: 700}), ...globals]}));
      return {workbook, xml: (await partsOf(workbook))['xl/styles.xml']};
    };
    const list = (xml, tag, item) => new RegExp(`<${tag}[^]*?</${tag}>`).exec(xml)[0].match(new RegExp(`<${item} [^>]*>`, 'g'));

    it('say what counts, and those that only Excel 2007 has are there if somebody uses them', async () => {
      const {workbook, xml} = await save([
        look(0),
        // only its font counts, and then all but its font
        look(0b111101, {font: 1}),
        look(0b000010, {format: 9}),
        look(0),
        look(0),
        parent(1, {font: 1}),
        parent(2, {format: 9}),
        parent(0),
        parent(2, {format: 10}),
        builtIn(0, 0),
        style(1, 'Strong'),
        more(1, 26),
        builtIn(2, 5),
        style(3, 'Not in use'),
        more(1, 27),
        builtIn(4, 1, 2),
        more(7, 1, 2),
        // damaged, or once more
        style(1, 'STRONG'),
        style(77, 'Nowhere'),
        style(5, 'Of a cell'),
        record(0x293, u16(1)),
      ]);
      // the last one
      expect(warningsOf(workbook)).to.deep.equal([['repairs', 1]]);
      expect(list(xml, 'cellStyles', 'cellStyle')).to.deep.equal([
        '<cellStyle name="Normal" xfId="0" builtinId="0"/>',
        '<cellStyle name="Strong" xfId="1" builtinId="26"/>',
        '<cellStyle name="Percent" xfId="2" builtinId="5"/>',
        '<cellStyle name="RowLevel_3" xfId="3" builtinId="1" iLevel="2" hidden="1" customBuiltin="1"/>',
      ]);
      const [normal, strong, percent] = list(xml, 'cellStyleXfs', 'xf');
      expect(normal).to.equal('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>');
      expect(strong).to.match(/fontId="[1-9]\d*" .* applyNumberFormat="0" applyFill="0" applyBorder="0" applyAlignment="0" applyProtection="0"/);
      expect(percent).to.match(/numFmtId="9" .* applyFont="0"/);
      const cells = list(xml, 'cellXfs', 'xf');
      const own = cells.filter(xf => !xf.includes('xfId="0"'));
      expect(own.map(xf => /xfId="(\d)"/.exec(xf)[1])).to.deep.equal(['1', '2', '2']);
      // what is not as in its style is of the cell, also if the file does not say it
      expect(own.map(xf => xf.includes('applyNumberFormat="1"'))).to.deep.equal([false, false, true]);
    });

    it('that are not there change nothing', async () => {
      const {xml} = await save([look(0), look(0), look(0), look(0), look(0), parent(1), parent(0), parent(9), parent(0)]);
      expect(list(xml, 'cellStyles', 'cellStyle')).to.deep.equal(['<cellStyle name="Normal" xfId="0" builtinId="0"/>']);
      expect(list(xml, 'cellStyleXfs', 'xf')).to.have.length(1);
    });
  });

  describe('how to say its texts in Japanese', () => {
    const wide = text => Buffer.from(text, 'utf16le');
    const phonetic = (text, runs, {font = 1, flags = 5, count = text.length} = {}) => {
      const data = cat(u16(font, flags, runs.length, count, count), wide(text), ...runs.map(run => u16(...run)));
      return cat(u16(1, data.length), data);
    };
    const string = (text, extra, runs = []) =>
      cat(
        u16(text.length),
        u8(1 | (extra ? 4 : 0) | (runs.length ? 8 : 0)),
        runs.length ? u16(runs.length) : u16(),
        extra ? u32(extra.length) : u16(),
        wide(text),
        ...runs.map(run => u16(...run)),
        extra || u16()
      );
    const table = (...strings) => record(0xfc, u32(strings.length, strings.length), ...strings);
    const FONTS = [X.font('Arial'), X.font('Meiryo', {height: 120}), X.xf()];
    const save = async (strings, more = []) => {
      const records = [0, 1, 2, 3].map(row => X.shared(row, 0, row)).concat(more);
      const workbook = await load(X.file(records, {globals: [...FONTS, ...strings]}));
      const parts = await partsOf(workbook);
      const items = parts['xl/sharedStrings.xml'].match(/<si>[^]*?<\/si>/g).map(xml => xml.slice(4, -5));
      return {workbook, parts, items, sheet: parts['xl/worksheets/sheet1.xml']};
    };
    const TOKYO = string('東京都', phonetic('トウキョウト', [[0, 0, 2], [5, 2, 1]]));

    it('is in the texts, with its font', async () => {
      const {workbook, parts, items} = await save([
        table(
          TOKYO,
          string('a<b', phonetic(' x & y', []), [[1, 0]]),
          // as Excel writes that there is nothing
          string('c', cat(u16(1, 12, 0, 0x37, 0, 0, 0, 0xff))),
          TOKYO
        ),
      ]);
      expect(workbook.warnings).to.deep.equal([]);
      expect(workbook.worksheets[0].getCell('A1').value).to.equal('東京都');
      const [, id] = /<phoneticPr fontId="(\d+)" type="fullwidthKatakana" alignment="left"\/>/.exec(items[0]);
      expect(items[0]).to.include('<t>東京都</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><rPh sb="2" eb="3"><t>ト</t></rPh><phoneticPr ');
      expect(parts['xl/styles.xml'].match(/<font>[^]*?<\/font>/g)[id]).to.include('Meiryo');
      expect(items[1]).to.include('<rPh sb="0" eb="3"><t xml:space="preserve"> x &amp; y</t></rPh>');
      expect(items.join('').match(/<phoneticPr/g)).to.have.length(2);
      // and again, from the .xlsx
      const again = await partsOf(await load(await workbook.xlsx.writeBuffer()));
      expect(again['xl/sharedStrings.xml']).to.equal(parts['xl/sharedStrings.xml']);
    });

    it('is shown by the cells that did it, also in another row', async () => {
      const info = (...words) => record(0xef, u16(...words));
      const shown = info(1, 0x3a, 2, 0, 0, 0, 0, 2, 9, 0, 255);
      const {workbook, sheet} = await save([table(TOKYO, string('b'), string('c'), string('d'))], [shown]);
      expect(workbook.warnings).to.deep.equal([]);
      expect(sheet).to.match(/<phoneticPr fontId="[1-9]\d*" type="Hiragana" alignment="center"\/>/);
      const cellsOf = xml => (xml.match(/<c r="[A-Z]+\d+"[^>]* ph="1"/g) || []).map(text => /r="(\w+)"/.exec(text)[1]);
      expect(cellsOf(sheet)).to.deep.equal(['A1', 'A3', 'A4']);
      workbook.worksheets[0].spliceRows(2, 0, ['new']);
      expect(cellsOf((await partsOf(workbook))['xl/worksheets/sheet1.xml'])).to.deep.equal(['A1', 'A4', 'A5']);
      // what Excel writes in every sheet
      const usual = await save([table(TOKYO, string('b'), string('c'), string('d'))], [info(0, 0x37, 0)]);
      expect(usual.sheet).not.to.include('phonetic');
    });

    it('goes on in another record, and a damaged one has a warning', async () => {
      const others = [string('b', phonetic('ab', [[0, 0, 5]])), string('c', phonetic('ab', [[2, 0, 1], [1, 1, 1]])), string('d', u16(1, 90, 0, 0, 1, 9, 9, 9))];
      const all = cat(u32(4, 4), TOKYO, ...others);
      const whole = await save([record(0xfc, all)]);
      expect(warningsOf(whole.workbook)).to.deep.equal([['phonetics', 3]]);
      expect(whole.items.map(xml => xml.includes('rPh'))).to.deep.equal([true, false, false, false]);
      // after the text itself, at any place
      for (let at = 8 + 7 + 6; at < 8 + TOKYO.length; at++) {
        const {items} = await save([record(0xfc, all.subarray(0, at)), record(0x3c, all.subarray(at))]);
        expect(items).to.deep.equal(whole.items);
      }
    });
  });

  describe('what Windows says about its printer', () => {
    // the size of the first part and of that of the driver
    const devmode = (name, driver, {size = 220, extra = driver.length} = {}) => {
      const bytes = Buffer.alloc(220);
      bytes.write(name, 'utf16le');
      u16(0x401, 0, size, extra).copy(bytes, 64);
      return cat(bytes, driver);
    };
    const PAPER = record(0xa1, u16(9, 100, 1, 1, 1, 2, 600, 600), X.f64(0.5), X.f64(0.5), u16(1));
    const save = async sheets => {
      const workbook = await load(X.container({Workbook: X.stream({sheets})}));
      const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
      const text = name => zip.file(name).async('string');
      const printerOf = async name => {
        const [, id] = /<pageSetup[^>]* r:id="(\w+)"/.exec(await text(`xl/${name}`)) || [];
        if (!id) return undefined;
        const [folder, file] = name.split('/');
        const rel = (await text(`xl/${folder}/_rels/${file}.rels`)).match(/<Relationship [^>]*>/g).find(one => one.includes(`"${id}"`));
        expect(rel).to.include('/printerSettings"');
        return zip.file(`xl/${/Target="\.\.\/([^"]*)"/.exec(rel)[1]}`).async('nodebuffer');
      };
      return {workbook, printerOf, types: await text('[Content_Types].xml'), text};
    };

    it('is in the new file, one for each sheet, also if it is long', async () => {
      const list = [devmode('One', u8(1, 2, 3)), devmode('Two', Buffer.alloc(9000, 7))];
      const pls = data => [record(0x4d, u16(0), data.subarray(0, 8000)), ...(data.length > 8000 ? [record(0x3c, data.subarray(8000))] : [])];
      const {workbook, printerOf, types, text} = await save(list.map((data, i) => ({name: `S${i}`, records: [...pls(data), PAPER, CELL]})));
      expect(workbook.warnings).to.deep.equal([]);
      for (const i of [0, 1]) expect((await printerOf(`worksheets/sheet${i + 1}.xml`)).equals(list[i])).to.equal(true);
      expect(types).to.include('spreadsheetml.printerSettings');
      expect(await text('xl/worksheets/sheet1.xml')).to.match(/<pageSetup [^>]*paperSize="9" orientation="portrait"/);
    });

    it('is not, with a warning, if it is of a Mac, of Excel 5.0 or damaged', async () => {
      const good = devmode('One', u8(1));
      const bad = [cat(u16(1), good), cat(u16(0), good, u8(0)), cat(u16(0), good.subarray(0, 60)), u16(0), u16()];
      for (const data of bad) {
        const {workbook, printerOf} = await save([{name: 'a', records: [record(0x4d, data), PAPER, CELL]}]);
        expect(warningsOf(workbook)).to.deep.equal([['printerSettings', 1]]);
        expect(await printerOf('worksheets/sheet1.xml')).to.equal(undefined);
        expect(workbook.worksheets[0].pageSetup.paperSize).to.equal(9);
      }
    });
  });

  describe('XML that a program put in the file', () => {
    const NS = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
    const about = n =>
      Buffer.from(`<?xml version="1.0"?><ds:datastoreItem ds:itemID="{5D4102A4-F742-4968-8007-6BAD40A7FBC${n}}" xmlns:ds="${NS}"/>`);
    const save = async (store, times = 1) => {
      let workbook = await load(X.container({Workbook: X.stream({sheets: [{name: 'a', records: [CELL]}]}), MsoDataStore: store}));
      const {warnings} = workbook;
      for (let i = 1; i < times; i++) workbook = await load(await workbook.xlsx.writeBuffer());
      const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
      const text = async name => (zip.file(name) ? zip.file(name).async('string') : '');
      const items = [];
      const targets = (rels, type) =>
        (rels.match(/<Relationship [^>]*>/g) || []).filter(rel => rel.includes(`/${type}"`)).map(rel => /Target="(?:\.\.\/)?([^"]*)"/.exec(rel)[1]);
      for (const target of targets(await text('xl/_rels/workbook.xml.rels'), 'customXml')) {
        const [props] = targets(await text(target.replace('/', '/_rels/').concat('.rels')), 'customXmlProps');
        items.push([await zip.file(target).async('nodebuffer'), props && (await zip.file(`customXml/${props}`).async('nodebuffer'))]);
      }
      return {lost: warningsOf({warnings}), items, types: await text('[Content_Types].xml')};
    };

    it('is in the new file with what is said about it, byte by byte', async () => {
      const texts = [
        Buffer.from('<?xml version="1.0" encoding="utf-8"?><a xmlns="urn:a">\u00e9</a>'),
        cat(u16(0xfeff), Buffer.from('<?xml version="1.0" encoding="utf-16"?><b/>', 'utf16le')),
        Buffer.from(`<?mso-contentType?><c>${'x'.repeat(9000)}</c>`),
      ];
      const store = {};
      texts.forEach((Item, i) => (store[`\u00c9A${i}`] = {Item, Properties: about(i)}));
      for (const times of [1, 2]) {
        const {lost, items, types} = await save(store, times);
        expect(lost).to.deep.equal([]);
        expect(items).to.deep.equal(texts.map((text, i) => [text, about(i)]));
        expect(types.match(/customXmlProperties\+xml/g)).to.have.property('length', 3);
      }
      expect((await save({})).items).to.deep.equal([]);
    });

    it('is not, with a warning, if it is damaged', async () => {
      const Item = Buffer.from('<a/>');
      const bad = ['', '<a>', '<x:a/>', '<!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>', 'text'].map(text => Buffer.from(text));
      for (const text of bad) {
        const {lost, items} = await save({one: {Item: text, Properties: about(1)}, two: {Item, Properties: about(2)}});
        expect(lost).to.deep.equal([['attachedXml', 1]]);
        expect(items).to.deep.equal([[Item, about(2)]]);
      }
      // the text is good, and what is said about it is not
      for (const text of [...bad, Item, Buffer.from(`<ds:datastoreItem ds:itemID="1" xmlns:ds="${NS}"/>`)]) {
        const {lost, items} = await save({one: {Item, Properties: text}});
        expect(lost).to.deep.equal([['attachedXml', 1]]);
        expect(items).to.deep.equal([[Item, undefined]]);
      }
      expect((await save({one: {}, two: {Item: null}})).lost).to.deep.equal([['attachedXml', 2]]);
    });
  });

  describe('how its ranges are sorted', () => {
    const {f64} = X;
    const later = (id, ...data) => record(id, u16(id, 0), Buffer.alloc(8), ...data);
    const property = (id, ...data) => cat(u16(id, 4 + cat(...data).length), ...data);
    const color = (kind, index, tint, rgb = 0) => cat(u8(kind * 2 + 1, index), u16(tint), u32(rgb));
    const look = (...list) => later(0x88d, u16(2, 0, list.length), ...list);
    const LOOKS = [
      look(property(0, u8(1)), property(1, color(2, 255, 0, 0xff30a0ff)), property(2, color(1, 64, 0))),
      look(property(5, color(3, 4, 16384))),
      look(property(2, color(2, 255, 0, 0xffcec7ff)), property(5, color(1, 10, 0))),
      look(
        property(3, u32(0), f64(90), f64(0), f64(0), f64(0), f64(0)),
        property(4, u16(0), f64(0), color(2, 255, 0, 0xffffffff)),
        property(4, u16(0), f64(1), color(2, 255, 0, 0xff000000))
      ),
    ];
    const sort = (flags, ...conditions) => [
      later(0x895, u16(flags), u32(1, 9, 0, 3), u32(conditions.length, 0)),
      ...conditions.map(([by, index]) => later(0x87f, u16(by * 2), u32(1, 9, 1, 1), u32(index, 0, 0))),
    ];
    const save = async (records, looks = LOOKS) => {
      const workbook = await load(X.file([...records, CELL], {globals: [...GLOBALS, ...looks]}));
      const parts = await partsOf(workbook);
      const [state = ''] = parts['xl/worksheets/sheet1.xml'].match(/<sortState.*<\/sortState>/) || [];
      const dxfs = parts['xl/styles.xml'].match(/<dxf>.*?<\/dxf>/g) || [];
      const found = (state.match(/<sortCondition [^>]*>/g) || []).map(xml => {
        const [, by, id] = /sortBy="(\w+)".* dxfId="(\d+)"/.exec(xml);
        return [by, dxfs[id]];
      });
      return {lost: warningsOf(workbook), state, found};
    };

    it('by the color of the cells or of the texts', async () => {
      const {lost, found} = await save(sort(0, [1, 0], [2, 1], [1, 2], [2, 2], [1, 3]));
      expect(lost).to.deep.equal([]);
      expect(found).to.deep.equal([
        ['cellColor', '<dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFA030"/><bgColor indexed="64"/></patternFill></fill></dxf>'],
        ['fontColor', '<dxf><font><color theme="4" tint="0.500015"/></font></dxf>'],
        ['cellColor', '<dxf><fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>'],
        ['fontColor', '<dxf><font><color rgb="FFFF0000"/></font></dxf>'],
        [
          'cellColor',
          '<dxf><fill><gradientFill degree="90"><stop position="0"><color rgb="FFFFFFFF"/></stop><stop position="1"><color rgb="FF000000"/></stop></gradientFill></fill></dxf>',
        ],
      ]);
    });

    it('is not there, with a warning, if the color is not or if it is the way of Excel 97', async () => {
      const [good] = LOOKS;
      // it does not have that part, there is no such look, and a cut one
      const cut = Array.from({length: good.length - 20}, (_, i) => record(0x88d, good.subarray(4, 16 + i)));
      const bad = [[[2, 0]], [[1, 1]], [[1, 9]], ...cut.map((_, i) => [[1, 4 + i]])];
      for (const conditions of bad) {
        const {lost, state} = await save(sort(0, ...conditions), [...LOOKS, ...cut]);
        expect(state).to.equal('');
        expect(lost).to.deep.equal([['sorts', 1]]);
      }
      // a color that is the automatic one
      const automatic = look(property(0, u8(1)), property(1, color(2, 255, 0, 1)), property(5, color(0, 0, 0)));
      expect((await save(sort(0, [2, 0]), [automatic])).lost).to.deep.equal([['sorts', 1]]);
      expect((await save(sort(0, [1, 0]), [automatic])).lost).to.deep.equal([]);
      const old = record(0x90, u16(0), u8(5, 0, 0), X.characters('Genre'), u8(0));
      expect((await save([old])).lost).to.deep.equal([['sorts', 1]]);
      // Excel 2007 says it in both ways
      expect((await save([old, ...sort(0, [1, 0])])).lost).to.deep.equal([]);
      // that of a table is a part of the table, and there is no filter for the other one
      expect((await save([old, ...sort(8, [1, 0])])).lost).to.deep.equal([['sorts', 1]]);
      expect((await save(sort(8, [1, 0]))).lost).to.deep.equal([]);
      expect(await save(sort(16, [1, 0]))).to.deep.equal({lost: [['sorts', 1]], state: '', found: []});
      // the strokes of the letters
      const {lost, found} = await save(sort(4, [1, 0]));
      expect(lost).to.deep.equal([['sorts', 1]]);
      expect(found).to.have.property('length', 1);
    });
  });
});
