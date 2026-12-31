// The links of an .xls: those that a cell has, and those of the workbook to other workbooks, with
// the formulas and the names that use them.
//
// data/xls/links.xlsx was made by hand, and LibreOffice made the .xls of it. What LibreOffice does not
// write is here as records.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');
const C = require('./chart-records');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, f64, cat, record} = X;
const DATA = path.join(__dirname, 'data/xls');

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const textsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files).filter(name => /\.(xml|rels)$/.test(name));
  const texts = await Promise.all(names.map(name => zip.files[name].async('string')));
  return Object.fromEntries(names.map((name, i) => [name, texts[i]]));
};
const plain = value => JSON.parse(JSON.stringify(value));
const unescape = text => text.replace(/&(lt|gt|quot|apos|amp);/g, (_, name) => ({lt: '<', gt: '>', quot: '"', apos: '\'', amp: '&'}[name]));
const all = (text, pattern) => Array.from(text.matchAll(pattern), ([, ...parts]) => parts.map(part => part && unescape(part)));

// what a file has of other workbooks: the place, the sheets and the values of each
const linksOf = texts =>
  Object.keys(texts)
    .filter(name => /^xl\/externalLinks\/[^/]*\.xml$/.test(name))
    .sort()
    .map(name => {
      const rels = texts[name.replace(/([^/]*)$/, '_rels/$1.rels')] || '';
      return {
        target: (all(rels, / Target="([^"]*)"/g)[0] || [])[0],
        sheets: all(texts[name], /<sheetName val="([^"]*)"/g).flat(),
        values: all(texts[name], /<cell r="([^"]*)"(?: t="([^"]*)")?><v>([^<]*)<\/v>/g),
      };
    });
const formulasOf = workbook => {
  const formulas = {};
  workbook.worksheets.forEach(sheet =>
    sheet.eachRow(row =>
      row.eachCell(cell => {
        if (cell.formula) formulas[cell.address] = cell.formula;
      })
    )
  );
  return formulas;
};
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);

// the workbook, the .xlsx that comes out, and that one read again
const save = async bytes => {
  const workbook = await load(bytes);
  const saved = await workbook.xlsx.writeBuffer();
  const texts = await textsOf(saved);
  return {workbook, texts, again: await load(saved), sheet: texts['xl/worksheets/sheet1.xml'], link: texts['xl/externalLinks/externalLink1.xml']};
};

const styles = [X.font('Arial'), X.xf()];
const OWN = record(0x1ae, u16(1, 0x401));
const book = (place, ...sheets) => record(0x1ae, u16(sheets.length), X.text16(place), ...sheets.map(X.text16));
const refs = (...list) => record(0x17, u16(list.length, ...list.flat()));
const name = (text, {flags = 0, scope = 0, tokens = u8()} = {}) =>
  record(0x23, u16(flags, scope, 0), X.text8(text), u16(tokens.length), tokens);
const cellOf = (ref, row, col) => cat(u8(0x5a), u16(ref, row, col));
const nameOf = (ref, number) => cat(u8(0x59), u16(ref), u32(number));

(engine && engine.name === 'rust' ? describe : describe.skip)('the links of an .xls', () => {
  describe('to other workbooks, in a file of LibreOffice', () => {
    let original;
    let originalTexts;
    let files;
    before(async () => {
      const bytes = fs.readFileSync(path.join(DATA, 'links.xlsx'));
      [original, originalTexts] = [await load(bytes), await textsOf(bytes)];
      files = await save(fs.readFileSync(path.join(DATA, 'links.xls')));
    });

    it('there is nothing to warn about', () => {
      expect(files.workbook.warnings).to.deep.equal([]);
      expect(files.again.warnings).to.deep.equal([]);
    });

    it('formulas and names are the same', () => {
      const formulas = formulasOf(original);
      expect(Object.keys(formulas)).to.have.length(5);
      // in an .xlsx a cell with a formula and a link has only the link in `cell.value`
      expect(formulasOf(files.workbook)).to.deep.equal({...formulas, A3: '1+2'});
      expect(formulasOf(files.again)).to.deep.equal(formulas);
      const names = plain(original.model.definedNames);
      expect(names).to.have.length(1);
      expect(plain(files.workbook.model.definedNames)).to.deep.equal(names);
      expect(plain(files.again.model.definedNames)).to.deep.equal(names);
    });

    it('the workbooks are at the same place, with their sheets', () => {
      const [mine, theirs] = [files.texts, originalTexts].map(linksOf);
      expect(theirs).to.have.length(2);
      expect(mine.map(({target, sheets}) => [target, sheets])).to.deep.equal(theirs.map(({target, sheets}) => [target, sheets]));
    });

    it('the last values are those of the cells that a formula uses', () => {
      const [mine, theirs] = [files.texts, originalTexts].map(linksOf);
      // LibreOffice leaves out what only a name uses
      expect(theirs[0].values.pop()).to.deep.equal(['B2', undefined, '0.25']);
      expect(mine.map(({values}) => values)).to.deep.equal(theirs.map(({values}) => values));
    });

    it('a cell with a formula keeps its link', () => {
      expect(files.workbook.getWorksheet('Sheet1').getCell('A3').formula).to.equal('1+2');
      expect(files.texts['xl/worksheets/sheet1.xml']).to.match(/<hyperlink ref="A3" r:id="rId\d"\/>/);
      expect(files.again.worksheets[0].getCell('A3').value).to.deep.equal({text: 3, hyperlink: 'https://example.com/formula'});
    });
  });

  describe('to other workbooks, as Excel writes them', () => {
    // MS-XLS 2.5.277
    const PLACES = {
      'the same folder': ['\x01other.xls', 'other.xls'],
      'a folder in it': ['\x01sub\x03other file.xls', 'sub/other%20file.xls'],
      'the folder above': ['\x01\x04\x04other.xls', '../../other.xls'],
      'the root of the volume': ['\x01\x02sub\x03other.xls', '/sub/other.xls'],
      'another volume': ['\x01\x01Dmy files\x03100%.xls', 'file:///D:\\my%20files\\100%25.xls'],
      'a server': ['\x01\x01@server\x03share\x03other.xls', 'file:///\\\\server\\share\\other.xls'],
      'a page': ['\x01\x05\x20http://example.com/a%20b/c d.xls', 'http://example.com/a%20b/c%20d.xls'],
      'a short address of a page': ['\x01\x05\x0ehttp://a.b/c.xls', 'http://a.b/c.xls'],
      'a page, after the folder of a copy': ['\x01\x01CTEMP\x03\x05\x0ehttp://a.b/c.xls', 'http://a.b/c.xls'],
      'the folder that Excel opens': ['\x01\x06other.xls', 'other.xls', 'xlStartup'],
      'the other one that it opens': ['\x01\x07other.xls', 'other.xls', 'xlAlternateStartup'],
      'the folder of the add-ins': ['\x01\x08SUB\x03OTHER.XLA', 'SUB/OTHER.XLA', 'xlLibrary'],
      'no folder, with letters of a language': ['žluť & co.xls', 'žluť%20&amp;%20co.xls'],
    };
    Object.entries(PLACES).forEach(([title, [place, target, type = 'externalLinkPath']]) => {
      it(`knows where it is: ${title}`, async () => {
        const globals = [...styles, book(place, 'Sheet1'), refs([0, 0, 0])];
        const {workbook, texts, again} = await save(X.file([X.formula(0, 0, cellOf(0, 0, 0), {result: 9})], {globals}));
        const rels = texts['xl/externalLinks/_rels/externalLink1.xml.rels'];
        expect(rels).to.contain(` Target="${target}"`).and.to.match(new RegExp(`/${type}" `));
        expect(workbook.worksheets[0].getCell('A1').value).to.deep.equal({formula: '[1]Sheet1!$A$1', result: 9});
        expect(warningsOf(workbook)).to.deep.equal([]);
        expect(formulasOf(again)).to.deep.equal({A1: '[1]Sheet1!$A$1'});
        expect(again.warnings).to.deep.equal([]);
      });
    });

    it('a formula may use many sheets, a name, and more than one workbook', async () => {
      const globals = [
        ...styles,
        OWN,
        book('\x01a.xls', 'One', 'Two', 'It\'s 3'),
        name('Total', {tokens: cat(u8(0x3a), u16(1, 1, 4, 2))}),
        name('Local', {scope: 3, tokens: cat(u8(0x3b), u16(0, 1, 0, 1, 0, 1))}),
        name('Broken', {tokens: u8(0x1c, 0x17)}),
        name('\x06', {flags: 1, tokens: cat(u8(0x3b), u16(0, 0, 0, 1, 0, 1))}),
        book('\x01b.xls', 'Sheet1'),
        refs([1, 0, 0], [1, 0, 1], [1, 2, 2], [2, 0, 0], [1, 0xfffe, 0xfffe], [0, 0, 0], [1, 0xffff, 0xffff]),
      ];
      const {workbook, link, again} = await save(
        X.file(
          [0, 1, 2, 3, 5, 6].map((ref, col) => X.formula(0, col, cellOf(ref, 0, 0xc000))).concat([1, 2, 9].map((number, col) => X.formula(1, col, nameOf(4, number), {result: 7}))),
          {globals}
        )
      );
      const expected = {
        A1: '[1]One!A1',
        B1: '[1]One:Two!A1',
        C1: '\'[1]It\'\'s 3\'!A1',
        D1: '[2]Sheet1!A1',
        E1: 'Sheet1!A1',
        F1: '#REF!',
        A2: '[1]!Total',
        B2: '\'[1]It\'\'s 3\'!Local',
      };
      expect(formulasOf(workbook)).to.deep.equal(expected);
      expect(formulasOf(again)).to.deep.equal(expected);
      // there is no ninth name
      expect(workbook.worksheets[0].getCell('C2').value).to.equal(7);
      expect(all(link, /<definedName name="([^"]*)"(?: refersTo="([^"]*)")?(?: sheetId="([^"]*)")?\/>/g)).to.deep.equal([
        ['Total', '=Two!$C$5', undefined],
        ['Local', '=One:Two!$A$1:$B$2', '2'],
        ['Broken', '=#REF!', undefined],
        ['_xlnm.Print_Area', '=One!$A$1:$B$2', undefined],
      ]);
    });

    it('keeps the last values of every kind, once and in order', async () => {
      const values = cat(
        cat(u8(1), f64(-1.5)),
        cat(u8(2), X.text16('a < b \x01 _x0041_')),
        cat(u8(4, 1), Buffer.alloc(7)),
        cat(u8(0x10, 0x2a), Buffer.alloc(7)),
        cat(u8(0), Buffer.alloc(8)),
        cat(u8(4, 0), Buffer.alloc(7)),
        cat(u8(1), f64(NaN))
      );
      const globals = [
        ...styles,
        book('\x01a.xls', 'One', 'Two'),
        record(0x59, u16(2, 1)),
        record(0x5a, u8(7, 1), u16(4), values),
        record(0x5a, u8(0, 0), u16(2), u8(1), f64(3)),
        record(0x59, u16(0xffff, 0)),
        record(0x5a, u8(255, 255), u16(65535), u8(1), f64(1e300)),
        // the same sheet once more
        record(0x59, u16(1, 1)),
        record(0x5a, u8(0, 0), u16(4), u8(1), f64(8)),
        // no such sheet
        record(0x59, u16(1, 9)),
        record(0x5a, u8(0, 0), u16(4), u8(1), f64(99)),
        refs([0, 0, 0]),
      ];
      const {workbook, link, again} = await save(X.file([X.number(0, 0, 1)], {globals}));
      expect(all(link, /<sheetData sheetId="(\d)"( refreshError="1")?/g)).to.deep.equal([['0', ' refreshError="1"'], ['1', undefined]]);
      expect(all(link, /<cell r="([^"]*)"(?: t="([^"]*)")?><v>([^<]*)<\/v>/g)).to.deep.equal([
        ['IV65536', undefined, '1e+300'],
        ['A3', undefined, '3'],
        ['A5', undefined, '8'],
        ['B5', undefined, '-1.5'],
        ['C5', 'str', 'a < b _x0001_ _x005F_x0041_'],
        ['D5', 'b', '1'],
        ['E5', 'e', '#N/A'],
        ['G5', 'b', '0'],
        ['H5', 'e', '#NUM!'],
      ]);
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(again.warnings).to.deep.equal([]);
    });

    it('a name may be in another workbook', async () => {
      const text = 'Rate';
      const tokens = cat(u8(0x3a), u16(0, 0, 0));
      const lbl = record(0x18, u16(0), u8(0, text.length), u16(tokens.length, 0, 0), u8(0, 0, 0, 0), X.characters(text), tokens);
      const {workbook, texts, again} = await save(X.file([X.number(0, 0, 1)], {globals: [...styles, book('\x01a.xls', 'My sheet'), refs([0, 0, 0]), lbl]}));
      const names = [{name: 'Rate', ranges: [], formula: '\'[1]My sheet\'!$A$1'}];
      expect(plain(workbook.model.definedNames)).to.deep.equal(names);
      expect(plain(again.model.definedNames)).to.deep.equal(names);
      expect(texts['xl/workbook.xml']).to.match(/<externalReferences><externalReference r:id="rId\d+"\/><\/externalReferences><definedNames>/);
    });

    it('a chart, a macro and the cell of a control may be in another workbook', async () => {
      // it has an even number of bytes
      const part = (kind, tokens) => cat(u16(kind, tokens.length + 7), u16(tokens.length), u32(0), tokens, u8(0));
      const anchor = [2, 1, 0, 2, 0, 3, 0, 6, 0];
      const run = part(4, nameOf(1, 1));
      const cell = part(0x14, cellOf(0, 4, 0));
      const series = C.box(
        0x1003,
        u16(1, 1, 3, 3, 1, 0),
        C.link(0),
        C.link(1, cat(u8(0x3b), u16(0, 0, 2, 0, 0))),
        C.link(2),
        C.link(3),
        record(0x1045, u16(0))
      );
      const shapes = [
        C.shape(C.chart({groups: [C.group(0x1017, u16(0, 150, 0))], list: [series]})),
        {type: 1, anchor, object: X.object(30, 2, {more: [run]})},
        {type: 201, anchor, object: X.object(17, 3, {more: [run, cell, cat(u16(0x0c, 20), Buffer.alloc(20))]})},
      ];
      const globals = [...styles, book('\x01a.xls', 'My sheet'), name('Run'), refs([0, 0, 0], [0, 0xfffe, 0xfffe])];
      const {workbook, texts, again} = await save(X.file([X.drawing(shapes)], {globals}));
      expect(warningsOf(workbook)).to.deep.equal([]);
      const parts = Object.keys(texts);
      const chart = texts[parts.find(part_ => /charts\/chart\d+\.xml$/.test(part_))];
      expect(chart).to.contain('<c:f>&apos;[1]My sheet&apos;!$A$1:$A$3</c:f>');
      expect(texts['xl/drawings/drawing1.xml']).to.contain('<xdr:sp macro="[1]!Run"');
      expect(texts[parts.find(part_ => /ctrlProp\d+\.xml$/.test(part_))]).to.contain('fmlaLink="&apos;[1]My sheet&apos;!$A$5"');
      expect(again.warnings).to.deep.equal([]);
    });

    it('the functions of the add-ins that came with Excel have no workbook', async () => {
      const globals = [
        ...styles,
        book('\x01\x08ANALYSIS\x03ATPVBAEN.XLA', 'Sheet1'),
        name('EDATE'),
        name('NotOfExcel'),
        record(0x1ae, u16(1, 0x3a01)),
        name('EOMONTH'),
        refs([0, 0xfffe, 0xfffe], [1, 0xfffe, 0xfffe]),
      ];
      // a function with a number: the name, the arguments and the call
      const call = (ref, number) => cat(u8(0x39), u16(ref), u32(number), u8(0x1e), u16(1), u8(0x1e), u16(2), u8(0x42, 3), u16(255));
      const {workbook} = await save(X.file([X.formula(0, 0, call(0, 1)), X.formula(1, 0, call(1, 1)), X.formula(2, 0, call(0, 2))], {globals}));
      expect(formulasOf(workbook)).to.deep.equal({A1: 'EDATE(1,2)', A2: 'EOMONTH(1,2)', A3: '[1]!NotOfExcel(1,2)'});
    });

    it('reads the data of a program that is open (DDE)', async () => {
      const matrix = cat(u8(1), u16(1), u8(1), f64(5), u8(2), X.text16('five'), u8(0), Buffer.alloc(8), u8(0x10, 0x07), Buffer.alloc(7));
      const item = (text, flags, more = u8()) => record(0x23, u16(flags, 0, 0), X.text8(text), more);
      const globals = [
        ...styles,
        book('Excel\x03[a.xls]Sheet1'),
        item('R1C1:R2C2', 2, matrix),
        item('StdDocumentName', 0x0a),
        refs([0, 0xfffe, 0xfffe]),
      ];
      const {workbook, link, texts, again} = await save(X.file([X.formula(0, 0, nameOf(0, 1), {result: 5})], {globals}));
      expect(formulasOf(workbook)).to.deep.equal({A1: '[1]!\'R1C1:R2C2\''});
      expect(formulasOf(again)).to.deep.equal({A1: '[1]!\'R1C1:R2C2\''});
      expect(link).to.contain('<ddeLink ddeService="Excel" ddeTopic="[a.xls]Sheet1"><ddeItems><ddeItem name="R1C1:R2C2" advise="1"><values rows="2" cols="2">');
      expect(all(link, /<value(?: t="([^"]*)")?><val>([^<]*)<\/val>/g)).to.deep.equal([['n', '5'], ['str', 'five'], ['nil', ''], ['e', '#DIV/0!']]);
      expect(link).to.contain('<ddeItem name="StdDocumentName" ole="1" advise="1"/>');
      expect(Object.keys(texts).filter(part => /externalLinks\/_rels/.test(part))).to.deep.equal([]);
      expect(again.warnings).to.deep.equal([]);
    });

    it('writes an item once, for Excel repairs a file with two that are only different in their capitals', async () => {
      const items = ['KRDMA.SON', 'krdma.SON', 'AYEN.SON'];
      const globals = [...styles, book('MTX\x03DATA'), ...items.map(text => record(0x23, u16(2, 0, 0), X.text8(text))), refs([0, 0xfffe, 0xfffe])];
      const {workbook, link} = await save(X.file(items.map((text, i) => X.formula(i, 0, nameOf(0, i + 1))), {globals}));
      expect(formulasOf(workbook)).to.deep.equal({A1: '[1]!KRDMA.SON', A2: '[1]!krdma.SON', A3: '[1]!AYEN.SON'});
      expect(all(link, /<ddeItem name="([^"]*)"/g).join()).to.equal('KRDMA.SON,AYEN.SON');
    });

    it('reads a link to a document of another program (OLE), with its last values', async () => {
      const item = (text, flags, more = u8()) => record(0x23, u16(flags), u32(7), X.text8(text), more);
      const values = cat(u8(0), u16(0), u8(1), f64(5));
      const places = {
        'C:\\my docs\\a.doc': 'file:///C:\\my%20docs\\a.doc',
        '\\\\server\\a.doc': 'file:///\\\\server\\a.doc',
        'a.doc': 'a.doc',
        'C:\x03a.doc': 'file:///C:\\a.doc',
      };
      for (const [place, target] of Object.entries(places)) {
        const globals = [...styles, book(`Word.Document.8\x03${place}`), item('!OLE_LINK1', 0x8012, values), refs([0, 0xfffe, 0xfffe])];
        const {workbook, link, texts, again} = await save(X.file([X.formula(0, 0, nameOf(0, 1), {result: 5})], {globals}));
        expect(workbook.worksheets[0].getCell('A1').value).to.deep.equal({formula: '[1]!\'!OLE_LINK1\'', result: 5});
        expect(link).to.match(/<oleLink xmlns:r="[^"]*" r:id="rId1" progId="Word.Document.8"><oleItems><mc:AlternateContent /);
        const about = 'name="!OLE_LINK1" icon="1" advise="1"';
        expect(link).to.contain(`<mc:Choice Requires="x14"><x14:oleItem ${about}><x14:values rows="1" cols="1"><value t="n"><val>5</val></value></x14:values></x14:oleItem></mc:Choice>`);
        // Excel 2007 does not know the values
        expect(link).to.contain(`<mc:Fallback><oleItem ${about}/></mc:Fallback></mc:AlternateContent></oleItems></oleLink>`);
        const rels = texts['xl/externalLinks/_rels/externalLink1.xml.rels'];
        expect(rels).to.contain(`/relationships/oleObject" Target="${target}" TargetMode="External"`);
        expect(warningsOf(workbook)).to.deep.equal([]);
        expect(formulasOf(again)).to.deep.equal(formulasOf(workbook));
        expect(again.warnings).to.deep.equal([]);
      }
    });

    it('says that the values of a document are cut, or that Excel had a copy of it', async () => {
      const values = cat(u8(1), u16(1), ...[1, 2, 3, 4].map(value => cat(u8(1), f64(value))));
      const linkOf = async (bytes, streams = {}) => {
        const item = record(0x23, u16(0x10), u32(7), X.text8('all'), bytes);
        const globals = [...styles, book('Word.Document.8\x03a.doc'), item, refs([0, 0xfffe, 0xfffe])];
        const Workbook = X.stream({sheets: [{name: 'Sheet1', records: [X.formula(0, 0, nameOf(0, 1), {result: 5})]}], globals});
        return save(X.container({Workbook, ...streams}));
      };
      const whole = await linkOf(values);
      expect(warningsOf(whole.workbook)).to.deep.equal([]);
      expect(whole.link).to.match(/<x14:values rows="2" cols="2">(<value t="n"><val>\d<\/val><\/value>){4}<\/x14:values>/);
      for (const size of [1, 5, values.length - 1]) {
        const {workbook, link, again} = await linkOf(values.subarray(0, size));
        expect(warningsOf(workbook)).to.deep.equal([['externalValues', 1]]);
        expect(link).to.contain('<oleItems><oleItem name="all"/></oleItems>');
        expect(warningsOf(again)).to.deep.equal([]);
      }
      const copies = {LNK00000007: {Contents: u8(1)}, LNK0000000A: {Contents: u8(1)}, LNKS: {Contents: u8(1)}, LNK00000009: u8(1)};
      const {workbook, again} = await linkOf(values, copies);
      expect(warningsOf(workbook)).to.deep.equal([['externalDocuments', 2]]);
      expect(warningsOf(again)).to.deep.equal([]);
    });

    it('a sheet does not have a name that is too long', async () => {
      const globals = [...styles, book('\x01a.xls', 'x'.repeat(40)), refs([0, 0, 0])];
      const {workbook, link} = await save(X.file([X.formula(0, 0, cellOf(0, 0, 0))], {globals}));
      expect(formulasOf(workbook)).to.deep.equal({A1: `[1]${'x'.repeat(31)}!$A$1`});
      expect(link).to.contain(`<sheetName val="${'x'.repeat(31)}"/>`);
    });

    it('reads those of Excel 5.0, that says a workbook once for each sheet', async () => {
      const text = value => cat(u8(value.length), Buffer.from(value, 'latin1'));
      const ref = (at, row, col) => cat(u8(0x5a), u16(at), Buffer.alloc(8), u16(0, 0, row), u8(col));
      const formula = (row, tokens) => X.formula(row, 0, tokens, {result: 4});
      const bytes = X.container({
        Book: X.stream({
          version: 0x500,
          globals: [
            record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, 5), Buffer.from('Arial')),
            record(0xe0, u16(0, 0, 1, 0x20), u32(0, 0)),
            record(0x16, u16(3)),
            record(0x17, text('\x01\x01Cfiles\x03[a.xls]One')),
            record(0x59, u16(1)),
            record(0x5a, u8(1, 0), u16(0), u8(1), f64(4), u8(2), text('é')),
            record(0x17, text('\x01[b.xls]Sheet1')),
            record(0x17, text('\x01\x01Cfiles\x03[a.xls]My sheet')),
            record(0x59, u16(1)),
            record(0x5a, u8(0, 0), u16(1), u8(4, 1), Buffer.alloc(7)),
          ],
          sheets: [{name: 'Old', records: [formula(0, ref(1, 0, 0)), formula(1, ref(2, 0, 0)), formula(2, ref(3, 1, 0)), formula(3, ref(9, 1, 0))]}],
        }),
      });
      const {workbook, texts, again} = await save(bytes);
      const formulas = {A1: '[1]One!$A$1', A2: '[2]Sheet1!$A$1', A3: '\'[1]My sheet\'!$A$2'};
      expect(formulasOf(workbook)).to.deep.equal(formulas);
      expect(formulasOf(again)).to.deep.equal(formulas);
      expect(workbook.worksheets[0].getCell('A4').value).to.equal(4);
      expect(linksOf(texts)).to.deep.equal([
        {target: 'file:///C:\\files\\a.xls', sheets: ['One', 'My sheet'], values: [['A1', undefined, '4'], ['B1', 'str', 'é'], ['A2', 'b', '1']]},
        {target: 'b.xls', sheets: ['Sheet1'], values: []},
      ]);
    });

    it('gives a workbook and a sheet a name that Excel takes in a formula, and says it', async () => {
      const globals = [...styles, book('\x01a[1]\x03sales[1].xls', 'a]b[c\\d', 'e:f?'), refs([0, 0, 0], [0, 1, 1])];
      const {workbook, texts, again} = await save(X.file([X.formula(0, 0, cellOf(0, 0, 0)), X.formula(1, 0, cellOf(1, 0, 0))], {globals}));
      expect(linksOf(texts).map(({target, sheets}) => [target, sheets])).to.deep.equal([['a[1]/sales(1).xls', ['a_b_c_d', 'e:f?']]]);
      const formulas = {A1: '[1]a_b_c_d!$A$1', A2: '\'[1]e:f?\'!$A$1'};
      expect(formulasOf(workbook)).to.deep.equal(formulas);
      expect(formulasOf(again)).to.deep.equal(formulas);
      expect(warningsOf(workbook)).to.deep.equal([['externalNames', 2]]);
    });

    describe('that are damaged', () => {
      it('has the value of a formula if its workbook is not known, and says it', async () => {
        const globals = [...styles, record(0x1ae, u16(1, 50), u8(0, 1)), refs([0, 0, 0])];
        const {workbook, texts} = await save(X.file([X.formula(0, 0, cellOf(0, 0, 0), {result: 9})], {globals}));
        expect(workbook.worksheets[0].getCell('A1').value).to.equal(9);
        expect(workbook.warnings.map(({feature, worksheet, count}) => [feature, worksheet, count])).to.deep.equal([
          ['externalLinks', undefined, 1],
          ['externalFormulas', 'Sheet1', 1],
        ]);
        expect(workbook.warnings[1].message).to.match(/another workbook/);
        expect(linksOf(texts)).to.deep.equal([]);
      });

      // LibreOffice writes only the first one for a workbook on a page
      it('says that the place of a workbook is not known, and keeps its values and formulas', async () => {
        for (const place of ['\x02', '\x01', '\x01\x05', '\x01\x05\x20', '\x07a.xls', '\x01a\x1fb.xls']) {
          const globals = [...styles, book(place, 'Sheet1'), record(0x59, u16(1, 0)), record(0x5a, u8(0, 0), u16(0), u8(1), f64(4)), refs([0, 0, 0])];
          const {workbook, texts, again} = await save(X.file([X.formula(0, 0, cellOf(0, 0, 0))], {globals}));
          expect(warningsOf(workbook)).to.deep.equal([['externalPlaces', 1]]);
          expect(formulasOf(again)).to.deep.equal({A1: '[1]Sheet1!$A$1'});
          expect(linksOf(texts)).to.deep.equal([{target: 'unknown', sheets: ['Sheet1'], values: [['A1', undefined, '4']]}]);
          expect(texts['xl/externalLinks/_rels/externalLink1.xml.rels']).to.contain('/xlExternalLinkPath/xlPathMissing"');
          expect(again.warnings).to.deep.equal([]);
        }
      });

      it('a workbook that nothing uses any more is not one', async () => {
        const globals = [...styles, book(' ', 'Sheet1'), book('\x01a.xls', 'Sheet1'), refs([0, 0, 0], [1, 0, 0])];
        const {workbook, texts} = await save(X.file([X.formula(0, 0, cellOf(0, 0, 0)), X.formula(1, 0, cellOf(1, 0, 0))], {globals}));
        expect(formulasOf(workbook)).to.deep.equal({A1: '#REF!', A2: '[1]Sheet1!$A$1'});
        expect(linksOf(texts)).to.have.length(1);
        expect(workbook.warnings).to.deep.equal([]);
      });

      it('says that values are cut, and keeps those before', async () => {
        const cells = [
          cat(u8(2, 0), u16(0), u8(1), f64(1), u8(2), u16(500)),
          cat(u8(0, 5), u16(1), u8(1), f64(1)),
          cat(u8(0, 0), u16(2), u8(77), f64(1)),
          u8(1),
        ];
        const globals = [...styles, book('\x01a.xls', 'One'), record(0x59, u16(4, 0)), ...cells.map(data => record(0x5a, data)), refs([0, 0, 0])];
        const {workbook, texts, again} = await save(X.file([X.number(0, 0, 1)], {globals}));
        expect(warningsOf(workbook)).to.deep.equal([['externalValues', 4]]);
        expect(linksOf(texts)[0].values).to.deep.equal([['A1', undefined, '1']]);
        expect(again.warnings).to.deep.equal([]);
      });

      it('gives good XML and no other error, whatever is cut or has no workbook', async () => {
        const whole = [
          book('\x01a.xls', 'One', 'Two'),
          name('Total', {tokens: cat(u8(0x3a), u16(1, 1, 4, 2))}),
          record(0x59, u16(1, 1)),
          record(0x5a, u8(1, 0), u16(0), u8(1), f64(4), u8(2), X.text16('abc')),
          refs([0, 0, 0], [7, 0, 0]),
        ];
        const files = [];
        whole.forEach((each, i) => {
          files.push(whole.filter((_, k) => k !== i));
          for (let size = 0; size < each.length - 4; size += 3) {
            files.push(whole.map((one, k) => (k === i ? record(one.readUInt16LE(0), one.subarray(4, 4 + size)) : one)));
          }
        });
        for (const records of files) {
          const formulas = [cellOf(0, 0, 0), cellOf(1, 0, 0), nameOf(0, 1)].map((tokens, row) => X.formula(row, 0, tokens, {result: 9}));
          const {again} = await save(X.file(formulas, {globals: [...styles, ...records]}));
          expect(again.warnings).to.deep.equal([]);
          expect(again.worksheets[0].getCell('A1').result || again.worksheets[0].getCell('A1').value).to.equal(9);
        }
      });
    });
  });

  describe('of a cell', () => {
    const CLASS = Buffer.from('d0c9ea79f9bace118c8200aa004ba90b', 'hex');
    const URL = Buffer.from('e0c9ea79f9bace118c8200aa004ba90b', 'hex');
    const wide = text => Buffer.from(`${text}\0`, 'utf16le');
    const PAGE = 'https://example.com/';
    const link = ([top, bottom, left, right], place = PAGE) =>
      record(0x1b8, u16(top, bottom, left, right), CLASS, u32(2, 3), URL, u32(wide(place).length), wide(place));
    const tip = ([top, bottom, left, right], text) => record(0x800, u16(0x800, top, bottom, left, right), wide(text));
    const listOf = xml => all(xml, /<hyperlink ref="([^"]*)"(?: r:id="[^"]*")?(?: tooltip="([^"]*)")?/g);

    it('is there if the cell is empty, or has a formula', async () => {
      const records = [
        X.label(0, 0, 'text'),
        X.formula(1, 0, cat(u8(0x1e), u16(5)), {result: 5}),
        link([0, 0, 0, 0]),
        link([1, 1, 0, 0]),
        tip([1, 1, 0, 0], 'a formula'),
        link([20, 20, 5, 5]),
        tip([20, 20, 5, 5], 'nothing here'),
      ];
      const {workbook, sheet, again} = await save(X.file(records));
      expect(workbook.warnings).to.deep.equal([]);
      expect(workbook.worksheets[0].getCell('A1').value).to.deep.equal({text: 'text', hyperlink: PAGE});
      expect(workbook.worksheets[0].getCell('A2').value).to.deep.equal({formula: '5', result: 5});
      expect(listOf(sheet)).to.deep.equal([['A1', undefined], ['A2', 'a formula'], ['F21', 'nothing here']]);
      expect(sheet).to.contain('<f>5</f><v>5</v>');
      expect(again.warnings).to.deep.equal([]);
    });

    it('of many cells is one link', async () => {
      const {workbook, sheet} = await save(X.file([X.label(1, 1, 'a'), X.number(2, 2, 5), link([1, 3, 1, 3])]));
      expect(workbook.worksheets[0].getCell('B2').value).to.deep.equal({text: 'a', hyperlink: PAGE});
      expect(listOf(sheet)).to.deep.equal([['B2:D4', undefined]]);
      expect(sheet).to.contain('<c r="C3"');
      expect(workbook.warnings).to.deep.equal([]);
    });

    it('of cells that cannot be is a warning', async () => {
      const {workbook, sheet} = await save(X.file([X.label(0, 0, 'a'), link([0, 0, 0, 0xff00]), link([0, 0, 0xff00, 0xff00]), link([0xffff, 0xffff, 255, 255]), link([3, 2, 0, 0]), tip([3, 2, 0, 0], 'of no cell')]));
      expect(warningsOf(workbook)).to.deep.equal([['hyperlinks', 3]]);
      expect(listOf(sheet)).to.deep.equal([['IV65536', undefined]]);
    });

    it('is the last one if a cell has more, with a warning', async () => {
      const [one, two] = ['https://example.com/1', 'https://example.com/2'];
      const blank = (row, col) => record(0x201, u16(row, col, 0));
      const records = [
        X.label(0, 0, 'a'),
        X.formula(1, 0, cat(u8(0x1e), u16(5)), {result: 5}),
        X.label(4, 1, 'b'),
        X.label(5, 1, 'c'),
        X.label(9, 0, 'd'),
        blank(9, 1),
        record(0xe5, u16(1, 9, 9, 0, 1)),
      ];
      const linksOfFile = [
        // a text
        ...[link([0, 0, 0, 0], one), link([0, 0, 0, 0], two), link([0, 0, 0, 0])],
        // a formula, a cell that is not there and one under a merged one
        ...[[1, 1, 0, 0], [2, 2, 0, 0], [9, 9, 1, 1]].flatMap(place => [link(place, one), link(place, two)]),
        // a cell of many
        ...[link([4, 6, 1, 1], one), link([5, 5, 1, 1], two)],
        // the same one again, but the last has another text
        ...[link([7, 7, 0, 0]), link([7, 7, 0, 0]), link([8, 8, 0, 0]), link([8, 8, 0, 0]), tip([8, 8, 0, 0], 'text')],
      ];
      const {workbook, sheet} = await save(X.file([...records, ...linksOfFile]));
      expect(warningsOf(workbook)).to.deep.equal([['overlappingHyperlinks', 7]]);
      const [{hyperlink}, b, c] = ['A1', 'B5', 'B6'].map(address => workbook.worksheets[0].getCell(address).value);
      expect([hyperlink, b.hyperlink, c.hyperlink]).to.deep.equal([PAGE, one, two]);
      expect(listOf(sheet).map(([ref]) => ref).sort()).to.deep.equal(['A1', 'A2', 'A3', 'A8', 'A9', 'B10', 'B5', 'B6', 'B7']);
    });

    it('of a cell under a merged one is there too', async () => {
      const blank = (row, col) => record(0x201, u16(row, col, 0));
      const merge = record(0xe5, u16(1, 0, 0, 0, 2));
      const other = 'https://example.com/other';
      const {sheet} = await save(X.file([X.label(0, 0, 'a'), blank(0, 1), blank(0, 2), merge, link([0, 0, 0, 0]), link([0, 0, 1, 1]), link([0, 0, 2, 2], other), tip([0, 0, 2, 2], 'other')]));
      expect(sheet).to.contain('<mergeCell ref="A1:C1"/>');
      expect(listOf(sheet)).to.deep.equal([['A1', undefined], ['B1', undefined], ['C1', 'other']]);
    });

    it('goes with the cells, and away with a new value', async () => {
      const workbook = await load(X.file([X.formula(4, 0, cat(u8(0x1e), u16(5))), X.label(5, 0, 'a'), X.label(5, 1, 'b'), link([4, 4, 0, 0]), link([5, 5, 0, 1]), link([9, 9, 0, 0])]));
      const [sheet] = workbook.worksheets;
      sheet.spliceRows(1, 2);
      sheet.getCell('B4').value = 'no link';
      const texts = await textsOf(await workbook.xlsx.writeBuffer());
      expect(listOf(texts['xl/worksheets/sheet1.xml']).map(([ref]) => ref).sort()).to.deep.equal(['A3', 'A4', 'A8']);
    });

    it('is not there if somebody does not want it', async () => {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(X.file([X.label(0, 0, 'a'), link([0, 0, 0, 0]), link([5, 5, 0, 0])]), {ignoreNodes: ['hyperlinks']});
      const texts = await textsOf(await workbook.xlsx.writeBuffer());
      expect(texts['xl/worksheets/sheet1.xml']).to.not.contain('hyperlink');
    });
  });
});
