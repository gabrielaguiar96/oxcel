// What an .xls has around its cells: comments, pictures, rules, filters, the page... and that it is
// in the .xlsx that comes out.
//
// The files in data/xls were made with XlsxWriter, and LibreOffice made an .xls of each. What
// LibreOffice does not write is here as records.
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');
const colCache = verquire('utils/col-cache');

const {u8, u16, u32, f64, cat, record} = X;
const DATA = path.join(__dirname, 'data/xls');

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const read = name => load(fs.readFileSync(path.join(DATA, name)));

// the parts of a file as text
const partsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const parts = {};
  await Promise.all(
    Object.keys(zip.files).map(async name => {
      parts[name] = await zip.files[name].async(/\.(xml|rels|vml)$/.test(name) ? 'string' : 'nodebuffer');
    })
  );
  return parts;
};
const find = (text, tag) => (text && (new RegExp(`<${tag}[ />](?:[^>]*/>|[^]*?</${tag}>|[^>]*>)`).exec(text) || [])[0]) || undefined;
const plain = value => JSON.parse(JSON.stringify(value));

// the .xls, the .xlsx that comes of it, that one read again, and the original
const roundTrip = async name => {
  const workbook = await read(`${name}.xls`);
  const bytes = await workbook.xlsx.writeBuffer();
  return {
    workbook,
    parts: await partsOf(bytes),
    saved: await load(bytes),
    original: await read(`${name}.xlsx`),
    originalParts: await partsOf(fs.readFileSync(path.join(DATA, `${name}.xlsx`))),
  };
};

const save = async (records, more) => {
  const workbook = await load(X.file(records, more));
  const parts = await partsOf(await workbook.xlsx.writeBuffer());
  return {workbook, sheet: workbook.worksheets[0], parts, xml: parts['xl/worksheets/sheet1.xml']};
};

const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);

describe('what an .xls has around its cells', () => {
  if (!engine || engine.name !== 'rust') return;

  describe('comments and pictures of LibreOffice', () => {
    let files;
    before(async () => {
      files = await roundTrip('objects');
    });

    it('there is nothing to warn about', () => {
      expect(files.workbook.warnings).to.deep.equal([]);
    });

    it('comments have their text, their author and their size', () => {
      const textOf = note => note.texts.map(({text}) => text).join('');
      const commentOf = (parts, address) => {
        const [, inside] = new RegExp(`<comment ref="${address}"[^]*?<text>([^]*?)</text>`).exec(parts['xl/comments1.xml']);
        return (inside.match(/<t[ >][^]*?<\/t>/g) || []).map(text => text.replace(/<[^>]*>/g, '')).join('');
      };
      // LibreOffice says so if there is none
      const nobody = 'Unknown Author';
      [['B2', 'Ana'], ['D4', 'Zé'], ['F10', nobody]].forEach(([address, author]) => {
        const {note} = files.workbook.getWorksheet('Notes').getCell(address);
        const text = commentOf(files.originalParts, address);
        expect(text).to.be.a('string');
        expect(textOf(note)).to.equal(text);
        expect(note.author).to.equal(author);
        expect(commentOf(files.parts, address)).to.equal(text);
      });
      const {size} = files.workbook.getWorksheet('Notes').getCell('D4').note;
      const {size: small} = files.workbook.getWorksheet('Notes').getCell('B2').note;
      expect(size.width / small.width).to.be.closeTo(3, 0.1);
      expect(size.height / small.height).to.be.closeTo(2, 0.1);
      // the comment that is always there, in the .xls, in what comes of it and in the original
      [files.workbook, files.saved, files.original].forEach(workbook => {
        const always = ['B2', 'D4'].map(address => !!workbook.getWorksheet('Notes').getCell(address).note.visible);
        expect(always).to.deep.equal([false, true]);
      });
      const [shapes] = Object.keys(files.parts).filter(name => /vmlDrawing\d+\.vml$/.test(name));
      const visible = files.parts[shapes].split('<v:shape ').filter(shape => shape.includes('<x:Visible'));
      expect(visible).to.have.length(1);
      expect(visible[0]).to.include('visibility:visible').and.to.include('<x:Row>3</x:Row><x:Column>3</x:Column>');
    });

    it('pictures have their bytes and their place', () => {
      const look = workbook =>
        workbook
          .getWorksheet('Pictures')
          .getImages()
          .map(({imageId, range: {tl, br}}) => ({
            from: [tl.nativeCol, tl.nativeRow],
            to: [br.nativeCol, br.nativeRow],
            data: Buffer.from(workbook.getImage(imageId).buffer).toString('hex'),
          }));
      const expected = look(files.original);
      expect(expected).to.have.length(4);
      expect(look(files.workbook).map(({from, data}) => [from, data])).to.deep.equal(expected.map(({from, data}) => [from, data]));
      expect(look(files.saved)).to.deep.equal(look(files.workbook));
      // the same picture is there once
      expect(files.workbook.model.media).to.have.length(3);
      expect(files.workbook.getWorksheet('Pictures').getImages()[2].range.hyperlinks.hyperlink).to.equal('https://example.com/x');
    });
  });

  describe('rules of LibreOffice', () => {
    let files;
    before(async () => {
      files = await roundTrip('rules');
    });

    it('all the data validations are those of the original', () => {
      const rulesOf = workbook => {
        const {model} = workbook.getWorksheet('DV').dataValidations;
        const rules = {};
        Object.keys(model).forEach(range => {
          const {type, operator = 'between', formulae = [], errorStyle = 'stop', ...rule} = plain(model[range]);
          const values = formulae.map(value => (/^\d{4}-/.test(value) ? value : String(value).replace(/^=/, '')));
          const {top, left, bottom, right} = colCache.decode(range.includes(':') ? range : `${range}:${range}`);
          for (let row = top; row <= bottom; row++) {
            for (let col = left; col <= right; col++) {
              rules[colCache.encodeAddress(row, col)] = {type, operator, values, errorStyle, prompt: rule.prompt, error: rule.error};
            }
          }
        });
        return rules;
      };
      const expected = rulesOf(files.original);
      expect(Object.keys(expected).length).to.be.above(10);
      // the formula of D10 is for this cell, but the keys of ExcelJS have the same text for both ranges
      ['E2', 'E3'].forEach(address => (expected[address].values = ['E2>$A$1']));
      expect(rulesOf(files.workbook)).to.deep.equal(expected);
      expect(rulesOf(files.saved)).to.deep.equal(expected);
    });

    it('conditional formats have their formulas and looks', () => {
      // without what is not there
      const looksOf = value =>
        value && typeof value === 'object'
          ? Object.fromEntries(Object.entries(value).filter(([, one]) => one).map(([name, one]) => [name, looksOf(one)]))
          : value;
      const rulesOf = (workbook, ref) => {
        const {rules} = workbook.getWorksheet('CF').conditionalFormattings.find(({ref: own}) => own === ref);
        return rules.map(({type, operator, formulae, style}) => ({type, operator, formulae: formulae.map(String), style: looksOf(style)}));
      };
      ['A1:A10', 'B1:B10'].forEach(ref => {
        const [one, two, three] = [files.workbook, files.saved, files.original].map(workbook => rulesOf(workbook, ref));
        expect(one.map(({type, operator, formulae}) => [type, operator, formulae])).to.deep.equal(
          three.map(({type, operator, formulae}) => [type, operator, formulae])
        );
        expect(two).to.deep.equal(one);
        expect(one[0].style.font.bold).to.equal(true);
        expect(one[0].style.font.color).to.deep.equal({argb: 'FF9C0006'});
        expect(one[0].style.fill.bgColor).to.deep.equal({argb: 'FFFFC7CE'});
      });
    });
  });

  describe('records that LibreOffice does not write', () => {
    // red, green and blue as one number, and the first byte is red
    const PNG = Buffer.from(
      '89504e470d0a1a0a0000000d4948445200000001000000010802000000907753de0000000c49444154789c63f8cfc0000003010100c9fe92ef0000000049454e44ae426082',
      'hex'
    );
    const globals = [X.font('Arial'), X.xf()];
    const withPictures = list => ({globals: [...globals, X.pictures(list)]});
    const png = {kind: 0xf01e, instance: 0x6e0, data: cat(Buffer.alloc(16), u8(255), PNG)};
    const anchor = [2, 1, 512, 2, 128, 3, 0, 6, 0];

    it('a picture without bytes', async () => {
      const {workbook, sheet, parts} = await save(
        [X.drawing([{props: [[260, 1]], flags: 0xa00, anchor, object: X.object(8, 1)}])],
        withPictures([{...png, data: png.data.subarray(0, 17)}])
      );
      expect(sheet.getImages()).to.have.length(1);
      expect(workbook.getImage(0).buffer).to.have.length(0);
      expect(parts).to.include.keys('xl/media/image1.png');
    });

    it('a picture that is cut, turned, with a line and a text for who does not see it', async () => {
      const text = Buffer.from('What it shows\0', 'utf16le');
      const props = [
        [4, 90 * 65536],
        [256, 16384],
        [259, 32768],
        [260, 1],
        [264, 32768],
        [448, 0x0000ff],
        [459, 19050],
        [462, 6],
        [511, 0x80008],
        [897, text],
      ];
      const {workbook, sheet, parts, xml} = await save(
        [X.drawing([{props, flags: 0xa40, anchor, object: X.object(8, 1)}])],
        withPictures([png])
      );
      expect(workbook.warnings).to.deep.equal([]);
      const [image] = sheet.getImages();
      expect(Buffer.compare(Buffer.from(workbook.getImage(image.imageId).buffer), PNG)).to.equal(0);
      expect(image.range.tl).to.include({nativeCol: 1, nativeRow: 2});
      const drawing = parts['xl/drawings/drawing1.xml'];
      expect(drawing.match(/<xdr:pic[ >]/g)).to.have.length(1);
      expect(find(drawing, 'a:srcRect')).to.equal('<a:srcRect t="25000" r="50000"/>');
      // an .xls turns it before it changes its sides, and an .xlsx after that
      expect(find(drawing, 'a:xfrm')).to.match(/rot="16200000"/).and.to.match(/flipH="1"/);
      expect(find(drawing, 'a:ln')).to.match(/w="19050"/).and.to.match(/FF0000/).and.to.match(/prstDash val="dash"/);
      expect(drawing).to.include('descr="What it shows"').and.to.include('contrast="-50000"');
      expect(xml).to.include('<drawing r:id=');
      expect(Object.keys(parts).filter(name => name.startsWith('xl/media/'))).to.have.length(1);
    });

    it('a comment with two fonts, and one without its box', async () => {
      const box = {
        type: 202,
        anchor: [3, 1, 0, 0, 0, 3, 0, 4, 0],
        object: X.object(25, 7, {more: [u16(13, 22), Buffer.alloc(22)]}),
        text: X.boxText('Ana:\nlook', [[0, 1], [4, 0], [9, 0]]),
      };
      const records = [
        X.drawing([box]),
        record(0x1c, u16(1, 1, 2, 7), X.text16('Ana'), u8(0)),
        record(0x1c, u16(5, 5, 0, 99), X.text16('Bob'), u8(0)),
      ];
      const {workbook, sheet} = await save(records, {globals: [X.font('Arial'), X.font('Tahoma', {weight: 700}), X.xf()]});
      const {note} = sheet.getCell('B2');
      expect(note.texts.map(({text, font}) => [text, font.name, !!font.bold])).to.deep.equal([
        ['Ana:', 'Tahoma', true],
        ['\nlook', 'Arial', false],
      ]);
      expect(note).to.include({author: 'Ana', visible: true, editAs: 'absolute'});
      expect(warningsOf(workbook)).to.deep.equal([['comments', 1]]);
    });

    it('a picture with a list of properties that is empty', async () => {
      const picture = {props: [[260, 1]], more: [X.art(0xf121, 0, 3), X.art(0xf122, 0, 3)], anchor, object: X.object(8, 1)};
      const {workbook, sheet} = await save([X.drawing([picture])], withPictures([png]));
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(sheet.getImages()).to.have.length(1);
    });

    it('the frame of a dialog and objects of other programs are in the warnings', async () => {
      const frame = {type: 201, anchor, object: X.object(15, 1)};
      const embedded = {props: [[260, 1]], anchor, object: X.object(8, 2, {more: [u16(9, 4), u32(0)]})};
      const {workbook, sheet} = await save([X.drawing([frame, embedded])], withPictures([png]));
      expect(warningsOf(workbook)).to.deep.equal([['formControls', 1], ['embeddedObjects', 1]]);
      expect(workbook.warnings[1].message).to.match(/^Some documents of other programs and ActiveX controls /);
      expect(sheet.getImages()).to.have.length(1);
    });

    it('a background', async () => {
      const bitmap = cat(u32(12), u16(2, 1, 1, 24), u8(1, 2, 3, 4, 5, 6, 0, 0));
      const {workbook, sheet, xml} = await save([record(0xe9, u16(9, 1), u32(bitmap.length), bitmap)]);
      const buffer = Buffer.from(workbook.getImage(sheet.getBackgroundImageId()).buffer);
      expect(buffer.toString('latin1', 0, 2)).to.equal('BM');
      expect(buffer.readUInt32LE(2)).to.equal(buffer.length);
      expect(buffer.readUInt32LE(10)).to.equal(26);
      expect(xml).to.include('<picture r:id=');
    });

    it('a rule of Excel 2003 with what Excel 2007 says about it', async () => {
      const search = cat(u8(0x17, 1, 0, 0x78), u8(0x4c), u16(0, 0xc000), u8(0x42, 2), u16(82));
      const more = (id, index, template, priority, flags, ...parameters) =>
        record(
          0x87b,
          u16(0x87b, 1),
          Buffer.alloc(8),
          u32(0),
          u16(id, index),
          u8(0, template),
          u16(priority),
          u8(flags, 0, 16),
          Buffer.concat([u16(...parameters), Buffer.alloc(16)], 16)
        );
      const old = (id, count) => record(0x1b0, u16(count, id << 1), u16(0, 4, 0, 0), u16(1, 0, 4, 0, 0));
      const rule = tokens => record(0x1b1, u8(2, 0), u16(tokens.length, 0), u32(0), u16(0), tokens);
      const {workbook, sheet} = await save([
        old(3, 3),
        rule(search),
        rule(u8(0x1d, 1)),
        rule(u8(0x1d, 0)),
        more(3, 0, 8, 2, 1, 0),
        more(3, 1, 27, 1, 3),
      ]);
      expect(workbook.warnings).to.deep.equal([]);
      const [{ref, rules}] = sheet.conditionalFormattings;
      expect(ref).to.equal('A1:A5');
      expect(rules.map(({type, operator, text, stopIfTrue}) => [type, operator, text, !!stopIfTrue])).to.deep.equal([
        ['duplicateValues', undefined, undefined, true],
        ['containsText', 'containsText', 'x', false],
        // nothing says more about this one, and Excel 2003 stops at the first that is true
        ['expression', undefined, undefined, true],
      ]);
    });

    it('a conditional format with a number format of the program', async () => {
      // their numbers are not those that a cell has
      const records = [21, 30, 14, 0, 4].flatMap((id, i) => [
        record(0x1b0, u16(1, (i + 1) << 1), u16(i, i, 0, 0), u16(1, i, i, 0, 0)),
        record(0x1b1, u8(2, 0), u16(2, 0), u32(0x0237ffff), u16(0), u8(0, id), u8(0x1d, 1)),
      ]);
      const {workbook} = await save(records);
      const formatsOf = book => book.worksheets[0].conditionalFormattings.map(({rules}) => rules[0].style.numFmt);
      const formats = ['d-mmm', '@', '0.00%', 'General', '#,##0.00'];
      expect(formatsOf(workbook)).to.deep.equal(formats);
      const saved = formatsOf(await load(await workbook.xlsx.writeBuffer()));
      expect(saved.map(({formatCode}) => formatCode)).to.deep.equal(formats);
    });

    it('a conditional format with the usual color of a text', async () => {
      const font = Buffer.alloc(118);
      u32(0xffffffff, 2, 400, 0).copy(font, 64);
      u32(0x7fff, 0, 0x9a, 1, 1, 1).copy(font, 80);
      const {workbook, parts} = await save([
        record(0x1b0, u16(1, 2), u16(0, 0, 0, 0), u16(1, 0, 0, 0, 0)),
        record(0x1b1, u8(2, 0), u16(2, 0), u32(0x043fffff), u16(0), font, u8(0x1d, 1)),
      ]);
      expect(workbook.worksheets[0].conditionalFormattings[0].rules[0].style.font.color).to.deep.equal({auto: true});
      expect(parts['xl/styles.xml']).to.include('<color auto="1"/>');
    });

    it('a conditional format that takes something away from a cell', async () => {
      // bold, italic, struck and underlined: what the format says about each one, and what it leaves as it is
      const font = ({weight = 400, options = 0, position = 0, line = 0, same = 0, others = [0, 0, 0], color = 0xffffffff}) =>
        cat(Buffer.alloc(64), u32(0xffffffff, options), u16(weight, position), u8(line, 0, 0, 0), u32(color, 0, same), u32(...others), Buffer.alloc(14));
      const LEFT_AND_TOP = 0x3fffff - 0x1400;
      const looks = [
        [0x04000000, font({same: 130})],
        [0x04000000, font({same: 128, others: [1, 1, 1]})],
        [0x04000000, font({same: 2, others: [1, 1, 1]})],
        [0x04000000, font({weight: 700, options: 2, line: 1})],
        // the color that Excel picks, and one of the palette
        [0x04000000, font({same: 130, others: [1, 1, 1], color: 0x7fff})],
        [0x04000000, font({same: 130, others: [1, 1, 1], color: 10})],
        // no line on the left, a thin one at the top, and nothing about the others
        [0x10000000 + LEFT_AND_TOP, cat(u32(0x100), u32(8))],
      ];
      const records = looks.flatMap(([flags, look], i) => [
        record(0x1b0, u16(1, (i + 1) << 1), u16(i, i, 0, 0), u16(1, i, i, 0, 0)),
        record(0x1b1, u8(2, 0), u16(2, 0), u32(flags), u16(0), look, u8(0x1d, 1)),
      ]);
      const {workbook, parts} = await save(records);
      const expected = [
        '<font><b val="0"/><u val="none"/><vertAlign val="baseline"/></font>',
        '<font><i val="0"/></font>',
        '<font><strike val="0"/></font>',
        '<font><b/><i/><u/><vertAlign val="baseline"/><strike val="0"/></font>',
        '<font><color auto="1"/></font>',
        '<font><color rgb="FFFF0000"/></font>',
        '<border><left/><top style="thin"><color rgb="FF000000"/></top></border>',
      ];
      const dxfsOf = files => files['xl/styles.xml'].match(/<dxf>[^]*?<\/dxf>/g).map(text => text.slice(5, -6));
      expect(dxfsOf(parts)).to.deep.equal(expected);
      expect(workbook.worksheets[0].conditionalFormattings.map(({rules}) => rules[0].style.font)[1]).to.deep.equal({italic: false});
      // and again, from the .xlsx, with another format for one of them
      const again = await load(await workbook.xlsx.writeBuffer());
      again.worksheets[0].conditionalFormattings[2].rules[0].style.font = {bold: true};
      const files = await partsOf(await again.xlsx.writeBuffer());
      const ids = files['xl/worksheets/sheet1.xml'].match(/dxfId="\d+"/g).map(text => Number(/\d+/.exec(text)[0]));
      expected[2] = '<font><b/></font>';
      expect(ids.map(id => dxfsOf(files)[id])).to.deep.equal(expected);
    });

    it('the rules that LibreOffice cannot write are one warning, with how many they are', async () => {
      const group = (id, count) => record(0x1b0, u16(count, id << 1), u16(0, 4, 0, 0), u16(1, 0, 4, 0, 0));
      const rule = (kind, operator, tokens) =>
        record(0x1b1, u8(kind, operator), u16(tokens.length, 0), u32(0), u16(0), tokens);
      const {workbook, sheet} = await save([
        // a text without what to do with it, nothing at all, a token that nobody knows, and a good one
        group(1, 4),
        rule(0, 0, u8(0x17, 1, 0, 0x78)),
        record(0x1b1, Buffer.alloc(0)),
        rule(2, 0, u8(0x7f)),
        rule(1, 5, u8(0x1e, 7, 0)),
        // and two that are not there
        group(2, 1),
        group(3, 1),
      ]);
      expect(sheet.conditionalFormattings.map(({rules}) => rules.map(({operator}) => operator))).to.deep.equal([
        ['greaterThan'],
      ]);
      expect(warningsOf(workbook)).to.deep.equal([['conditionalFormattings', 5]]);
    });

    // a filter of Excel 2003: two values to compare with
    const text = string => [u8(6, 2), u32(0), u8(string.length, 0, 0, 0)];
    const none = [u8(0, 0), Buffer.alloc(8)];
    const filter = (column, flags, one, two = none, ...strings) =>
      record(0x9e, u16(column, flags), ...one, ...two, ...strings.map(X.characters));
    // and one of Excel 2007, with a record for each value
    const newFilter = (column, {kind = 0, moment = 0, values = [], dates = [], look = Buffer.alloc(0)}) =>
      cat(
        record(
          0x87e,
          u16(0x87e, 1, 0, 9, 0, 5),
          u16(column),
          u32(0, kind, moment, values.length, dates.length),
          u16(8),
          u32(0, 0xffffffff),
          Buffer.alloc(16),
          look
        ),
        ...[...values, ...dates].map(value => record(0x87f, u16(0x87f, 0), Buffer.alloc(8), value))
      );
    // the range of the filter
    const filterName = [
      record(0x1ae, u16(1, 0x401)),
      record(0x17, u16(1, 0, 0, 0)),
      record(0x18, u16(0x21), u8(0, 1), u16(11, 0, 1), u8(0, 0, 0, 0, 0, 13), u8(0x3b), u16(0, 0, 9, 0, 5)),
    ];

    it('filters: with or, the highest, lists, dates, moments, icons and colors', async () => {
      const color = cat(u32(0x20000000), u16(0), u16(1 << 10), u16((10 << 0) | (13 << 7)));
      const records = [
        record(0x9d, u16(6)),
        filter(0, 1 | 4, [u8(4, 4), f64(5)], text('a*'), 'a*'),
        filter(1, 16 | 32 | 64 | (15 << 7), [u8(4, 6), f64(9)]),
        newFilter(2, {
          values: [cat(u8(6, 2), u32(0), u8(3, 0, 0, 0), X.characters('two')), cat(u8(12, 2), Buffer.alloc(8))],
          dates: [cat(u16(2020, 5), u32(17), u16(0, 0, 0, 0), u32(0, 1))],
        }),
        newFilter(3, {moment: 25}),
        newFilter(4, {kind: 3, look: u32(8, 2)}),
        newFilter(5, {kind: 1, look: color}),
      ];
      const {workbook, sheet} = await save(records, {after: filterName});
      expect(sheet.autoFilter).to.equal('A1:F10');
      expect(workbook.warnings).to.deep.equal([]);
      const xml = sheet.model.preserved.elements.find(element => element.startsWith('<autoFilter'));
      expect(xml.match(/<filterColumn .*?<\/filterColumn>/g)).to.deep.equal([
        '<filterColumn colId="0"><customFilters><customFilter operator="greaterThan" val="5"/><customFilter val="a*"/></customFilters></filterColumn>',
        '<filterColumn colId="1"><top10 percent="1" val="15" filterVal="9"/></filterColumn>',
        '<filterColumn colId="2"><filters blank="1"><filter val="two"/><dateGroupItem year="2020" month="5" dateTimeGrouping="month"/></filters></filterColumn>',
        '<filterColumn colId="3"><dynamicFilter type="Q2"/></filterColumn>',
        '<filterColumn colId="4"><iconFilter iconSet="4Arrows" iconId="2"/></filterColumn>',
        '<filterColumn colId="5"><colorFilter dxfId="0"/></filterColumn>',
      ]);
      expect(workbook.model.preserved.styles.dxfs).to.have.length(1);
      expect(workbook.model.preserved.styles.dxfs[0].xml).to.match(/^<dxf><fill>.*<\/dxf>$/);
    });

    it('the filter of Excel 5.0, that has another name for its range', async () => {
      const letters = string => Buffer.from(string, 'latin1');
      const font = record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, 5), letters('Arial'));
      const area = cat(u8(0x3b), u16(0xffff), Buffer.alloc(8), u16(0, 0, 0, 9), u8(0, 5));
      const start = [
        font,
        record(0xe0, u16(0, 0, 1, 0x20), u32(0, 0)),
        record(0x18, u16(1), u8(0, 15), u16(area.length, 1, 1), u8(0, 0, 0, 0), letters('_FilterDatabase'), area),
      ];
      const nameOf = async records => {
        const workbook = await load(
          X.container({Book: X.stream({version: 0x500, globals: start, sheets: [{name: 'Old', records: [record(0x9d, u16(6)), ...records]}]})})
        );
        expect(workbook.warnings).to.deep.equal([]);
        expect(workbook.worksheets[0].autoFilter).to.equal('A1:F10');
        const parts = await partsOf(await workbook.xlsx.writeBuffer());
        expect(parts['xl/workbook.xml']).to.include('name="_xlnm._FilterDatabase"').and.to.not.include('name="_FilterDatabase"');
        return find(parts['xl/worksheets/sheet1.xml'], 'autoFilter');
      };
      expect(await nameOf([])).to.equal('<autoFilter ref="A1:F10"/>');
      expect(await nameOf([record(0x9e, u16(1, 0), ...text('a*'), ...none, letters('a*'))])).to.equal(
        '<autoFilter ref="A1:F10"><filterColumn colId="1"><customFilters><customFilter val="a*"/></customFilters></filterColumn></autoFilter>'
      );
    });

    it('scenarios, breaks of columns, passwords, and what Excel 2002 and later protect or ignore', async () => {
      const feature = (kind, size, ...data) =>
        record(0x868, u16(0x868, 0), Buffer.alloc(8), u16(kind), u8(0), u32(0), u16(1), u32(size), u16(0), u16(1, 3, 0, 1), ...data);
      const records = [
        record(0x12, u16(1)),
        record(0x13, u16(0xabcd)),
        record(0x1a, u16(1, 3, 0, 255)),
        record(0xae, u16(1, 0, 0, 0)),
        record(0xaf, u16(1), u8(1, 0, 4, 2, 3), X.characters('Best'), X.text16('Ana'), X.text16('ok'), u16(1, 2), X.text16('7.5'), u16(0)),
        feature(2, 0, u32(0, 0x1234), X.text16('Mine')),
        feature(3, 4, u32(4)),
        feature(4, 0),
        record(0x86c, u16(0x86c, 1, 4, 4, 2, 2), u32(0)),
      ];
      const start = [X.font('Arial'), X.xf(), record(0x12, u16(1)), record(0x13, u16(0xbeef)), record(0x5b, u16(1, 0), X.text16('Eva'))];
      const {workbook, sheet, parts} = await save(records, {globals: start});
      expect(sheet.model.preserved.elements).to.deep.equal([
        '<protectedRanges><protectedRange password="1234" sqref="A2:B4" name="Mine"/></protectedRanges>',
        '<scenarios current="0" show="0"><scenario name="Best" locked="1" count="1" user="Ana" comment="ok"><inputCells r="C2" val="7.5"/></scenario></scenarios>',
        '<colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>',
        '<cellWatches><cellWatch r="C5"/></cellWatches>',
        '<ignoredErrors><ignoredError sqref="A2:B4" numberStoredAsText="1"/></ignoredErrors>',
      ]);
      expect(sheet.sheetProtection).to.include({sheet: true, password: 'ABCD'});
      const lock = '<workbookProtection workbookPassword="BEEF" lockStructure="1"/>';
      expect(workbook.model.preserved.elements).to.deep.equal(['<fileSharing readOnlyRecommended="1" userName="Eva"/>']);
      expect(parts['xl/workbook.xml']).to.include('<fileSharing readOnlyRecommended="1" userName="Eva"/>').and.to.include(lock);
      // and after one more time
      const again = await load(await workbook.xlsx.writeBuffer());
      expect((await partsOf(await again.xlsx.writeBuffer()))['xl/workbook.xml']).to.include(lock);
      expect(warningsOf(workbook)).to.deep.equal([['smartTags', 1]]);
    });

    it('how a range is sorted, and how a workbook calculates', async () => {
      const big = (...range) => u32(...range);
      const condition = (flags, list, ...range) =>
        record(0x87f, u16(0x87f, 0), Buffer.alloc(8), u16(flags), big(...range), u32(0, 0, list.length), list ? X.characters(list) : Buffer.alloc(0));
      const records = [
        record(0x0d, u16(0)),
        record(0x0c, u16(50)),
        record(0x0f, u16(0)),
        record(0x11, u16(1)),
        record(0x10, f64(0.5)),
        record(0x895, u16(0x895, 0), Buffer.alloc(8), u16(2), big(1, 9, 0, 3), u32(2, 0)),
        condition(1, '', 1, 9, 1, 1),
        condition(0, 'low,high', 1, 9, 2, 2),
      ];
      const {workbook, sheet} = await save(records, {globals: [X.font('Arial'), X.xf(), record(0x0e, u16(0))]});
      expect(sheet.model.preserved.elements).to.deep.equal([
        '<sortState caseSensitive="1" ref="A2:D10"><sortCondition descending="1" ref="B2:B10"/><sortCondition ref="C2:C10" customList="low,high"/></sortState>',
      ]);
      expect(workbook.model.preserved.elements).to.deep.equal([
        '<calcPr calcMode="manual" refMode="R1C1" iterate="1" iterateCount="50" iterateDelta="0.5" fullPrecision="0"/>',
      ]);
    });

    it('the headers of the first page and of the even ones, and the view of the pages', async () => {
      const {sheet, xml} = await save([
        record(0x14, X.text16('&Lodd')),
        record(0x89c, u16(0x89c, 0), Buffer.alloc(24), u16(3 | 4 | 8, 4, 0, 5, 4), X.text16('even'), X.text16('first'), X.text16('foot')),
        record(0x88b, u16(0x88b, 0), Buffer.alloc(8), u16(80, 1)),
        record(0x23e, u16(0x6b6, 0, 0, 0x40, 0, 0, 0, 0, 0)),
      ]);
      expect(sheet.headerFooter).to.include({differentFirst: true, differentOddEven: true, oddHeader: '&Lodd'});
      expect(sheet.headerFooter).to.include({evenHeader: 'even', firstHeader: 'first', firstFooter: 'foot'});
      expect(find(xml, 'headerFooter')).to.include('<evenHeader>even</evenHeader>').and.to.include('<firstFooter>foot</firstFooter>');
      expect(sheet.views[0]).to.include({style: 'pageLayout', showRuler: false, zoomScale: 80});
      expect(xml).to.include('view="pageLayout"');
    });

    describe('what a window shows, in a file of LibreOffice', () => {
      let files;
      before(async () => {
        files = await roundTrip('view');
      });
      const viewOf = (parts, n) => {
        const [, attributes] = /<sheetView ([^>]*?)\/?>/.exec(parts[`xl/worksheets/sheet${n}.xml`]);
        const names = ['showFormulas', 'showZeros', 'showOutlineSymbols', 'defaultGridColor', 'colorId'];
        return names.map(name => (new RegExp(` ${name}="([^"]*)"`).exec(` ${attributes}`) || [])[1]);
      };

      it('zeros and the signs of an outline that are hidden stay hidden', () => {
        expect(viewOf(files.originalParts, 1)).to.deep.equal([undefined, '0', '0', undefined, undefined]);
        [1, 2].forEach(n => expect(viewOf(files.parts, n)).to.deep.equal(viewOf(files.originalParts, n)));
        expect(files.workbook.warnings).to.deep.equal([]);
      });

      it('MMULT has its two arguments', () => {
        const [mine, theirs] = [files.workbook, files.original].map(workbook => workbook.getWorksheet('Formulas'));
        ['D1', 'G1'].forEach(address => expect(plain(mine.getCell(address).value)).to.deep.equal(plain(theirs.getCell(address).value)));
        expect(mine.getCell('G1').formula).to.equal('SUM(MMULT(A1:B2,A1:B2))');
      });
    });

    it('how a sheet calculates and scrolls', async () => {
      const {xml, sheet} = await save([X.number(0, 0, 1), record(0x81, u16(0xf0e0)), record(0x23e, u16(0x6b6, 0, 0, 0x40, 0, 0, 0, 0, 0))]);
      expect(xml).to.include(
        '<sheetPr syncHorizontal="1" syncVertical="1" transitionEvaluation="1" transitionEntry="1"><outlinePr applyStyles="1"/><pageSetUpPr autoPageBreaks="0"/></sheetPr>'
      );
      expect(sheet.model.preserved.elements).to.have.length(1);
      const usual = await save([X.number(0, 0, 1), record(0x81, u16(0x4c1)), record(0x23e, u16(0x6b6, 0, 0, 0x40, 0, 0, 0, 0, 0))]);
      expect((usual.sheet.model.preserved || {}).elements).to.equal(undefined);
      expect((await save([X.number(0, 0, 1)])).sheet.model.preserved).to.equal(undefined);
    });

    // Each element that ExcelJS does not model is a text, and the writer puts it in the part by rules of its own:
    // ../../lib/xlsx/keep/rules.js. So this looks for all that is in the texts, in the file and in the next one
    it('all that ExcelJS does not model is in the file, and in the one that comes of it', async () => {
      const condition = (...range) => record(0x87f, u16(0x87f, 0), Buffer.alloc(8), u16(1), u32(...range), u32(0, 0, 3), X.characters('a,b'));
      const sort = (flags, ...range) => record(0x895, u16(0x895, 0), Buffer.alloc(8), u16(flags), u32(...range), u32(1, 0));
      const feature = (kind, size, ...data) =>
        record(0x868, u16(0x868, 0), Buffer.alloc(8), u16(kind), u8(0), u32(0), u16(1), u32(size), u16(0), u16(1, 3, 0, 1), ...data);
      const pages = record(0x89c, u16(0x89c, 0), Buffer.alloc(24), u16(0, 0, 0, 0, 0));
      const view = record(0x23e, u16(0x60d, 0, 0, 10, 0, 0, 0, 0, 0));
      const [first, second] = [
        [
          record(0x0d, u16(0)),
          record(0x0c, u16(50)),
          record(0x0f, u16(0)),
          record(0x11, u16(1)),
          record(0x10, f64(0.5)),
          record(0x5f, u16(0)),
          record(0x81, u16(0xf0e0)),
          record(0x1a, u16(1, 3, 0, 255)),
          X.number(0, 0, 1),
          record(0x9b),
          record(0x9d, u16(6)),
          filter(0, 1 | 4, [u8(4, 4), f64(5)], text('a*'), 'a*'),
          filter(1, 16 | 32 | 64 | (15 << 7), [u8(4, 6), f64(9)]),
          newFilter(2, {values: [cat(u8(12, 2), Buffer.alloc(8))], dates: [cat(u16(2020, 5), u32(17), u16(1, 2, 3, 0), u32(0, 5))]}),
          newFilter(3, {moment: 25}),
          newFilter(4, {kind: 3, look: u32(8, 2)}),
          newFilter(5, {kind: 2, look: cat(u32(0x20000000), u16(0), u16(1 << 10), u16((10 << 0) | (13 << 7)))}),
          sort(2 | (2 << 3), 1, 9, 0, 5),
          condition(1, 9, 1, 1),
          record(0xae, u16(1, 0, 0, 0)),
          record(0xaf, u16(1), u8(1, 1, 4, 2, 3), X.characters('Best'), X.text16('Ana'), X.text16('ok'), u16(1, 2), X.text16('7.5'), u16(0)),
          pages,
          view,
          feature(2, 0, u32(0, 0x1234), X.text16('Mine')),
          feature(3, 4, u32(0xff)),
          record(0x86c, u16(0x86c, 1, 4, 4, 2, 2), u32(0)),
        ],
        [X.number(0, 0, 1), sort(3, 0, 3, 0, 5), condition(0, 0, 0, 5), record(0x14, X.text16('&Lodd')), pages, view],
      ];
      const start = [X.font('Arial'), X.xf(), record(0x5b, u16(1, 0x4321), X.text16('Eva')), record(0x40, u16(1)), record(0x8d, u16(1)), record(0x0e, u16(0))];
      const sheets = [{name: 'First', records: first}, {name: 'Second', records: second}];
      const workbook = await load(X.container({Workbook: X.stream({sheets, globals: start, after: filterName})}));
      expect(workbook.warnings).to.deep.equal([]);
      const kept = {'xl/workbook.xml': workbook.model.preserved.elements};
      workbook.worksheets.forEach((sheet, i) => (kept[`xl/worksheets/sheet${i + 1}.xml`] = sheet.model.preserved.elements));

      // [[an element with those that it is in, its attributes and its text]] of a part
      const tagsOf = xml => {
        const [list, open] = [[], []];
        xml.replace(/<(\/?)([\w:]+)([^>]*?)(\/?)>/g, (_tag, isEnd, name, attributes, isClosed) => {
          if (isEnd) {
            open.pop();
            return;
          }
          list.push([[...open, name].join('/'), attributes.trim().split(/(?<=") /).filter(Boolean)]);
          if (!isClosed) open.push(name);
        });
        return list;
      };
      const names = Object.values(kept).flatMap(list => tagsOf(list.join('')).map(([tag]) => tag.split('/')[0]));
      expect([...new Set(names)].sort()).to.deep.equal([
        'autoFilter',
        'calcPr',
        'cellWatches',
        'colBreaks',
        'fileSharing',
        'headerFooter',
        'ignoredErrors',
        'protectedRanges',
        'scenarios',
        'sheetPr',
        'sheetViews',
        'sortState',
        'workbookPr',
      ]);

      const look = parts =>
        Object.entries(kept).forEach(([name, list]) => {
          const now = tagsOf(parts[name].replace(/^.*?<(?:workbook|worksheet)\b[^>]*>/s, ''));
          tagsOf(list.join('')).forEach(([tag, attributes]) => {
            const at = now.findIndex(([other, all]) => other === tag && attributes.every(item => all.includes(item)));
            expect(at, `${name} ${tag} ${attributes}`).to.be.above(-1);
            now.splice(at, 1);
          });
        });
      const saved = await workbook.xlsx.writeBuffer();
      look(await partsOf(saved));
      look(await partsOf(await (await load(saved)).xlsx.writeBuffer()));
    });

    it('comments, errors and copies on the paper', async () => {
      const setup = (flags, copies) => record(0xa1, u16(9, 100, 1, 1, 1, flags, 600, 600), f64(0.5), f64(0.5), u16(copies));
      const pageOf = async (...values) => (await save([X.number(0, 0, 1), setup(...values)])).sheet.pageSetup;
      expect(await pageOf(2 | 32 | (3 << 10), 3)).to.include({cellComments: 'asDisplayed', errors: 'NA', copies: 3});
      expect(await pageOf(2 | 32 | 512 | (1 << 10), 1)).to.include({cellComments: 'atEnd', errors: 'blank'});
      // without the data of a printer the copies mean nothing
      const plainOne = await pageOf(2 | 4 | 512, 3);
      expect(plainOne).to.include({cellComments: 'None', errors: 'displayed'}).and.not.have.property('copies');
      // Excel does not open an .xlsx with these
      expect(await pageOf(2, 48911)).to.not.have.property('copies');
      const scaleOf = async scale => (await save([X.number(0, 0, 1), record(0xa1, u16(9, scale, 1, 1, 1, 2, 600, 600), f64(0.5), f64(0.5), u16(1))])).sheet.pageSetup.scale;
      expect([await scaleOf(9), await scaleOf(10), await scaleOf(400), await scaleOf(401)]).to.deep.equal([100, 10, 400, 100]);
      const {xml} = await save([X.number(0, 0, 1), setup(2 | 32 | 512 | (2 << 10), 2)]);
      expect(find(xml, 'pageSetup')).to.match(/ cellComments="atEnd" errors="dash".* copies="2"/);
    });

    it('sheets that are selected together stay so', async () => {
      const view = isSelected => [X.number(0, 0, 1), record(0x23e, u16(isSelected ? 0x2b6 : 0xb6, 0, 0, 0x40, 0, 0, 0, 0, 0))];
      const selected = async (...list) => {
        const workbook = await load(X.container({Workbook: X.stream({sheets: list.map((is, i) => ({name: `S${i}`, records: view(is)}))})}));
        const parts = await partsOf(await workbook.xlsx.writeBuffer());
        return list.map((_, i) => / tabSelected="1"/.test(parts[`xl/worksheets/sheet${i + 1}.xml`]));
      };
      expect(await selected(true, false, true)).to.deep.equal([true, false, true]);
      expect(await selected(true, false, false)).to.deep.equal([false, false, false]);
    });

    it('formulas that show stay so', async () => {
      const {xml} = await save([X.number(0, 0, 1), record(0x23e, u16(0x6b7, 0, 0, 0x40, 0, 0, 0, 0, 0))]);
      expect(xml).to.match(/<sheetView [^>]*showFormulas="1"/);
    });

    it('the color of the lines between the cells is the one that is most like it, with a warning if it is another', async () => {
      const linesOf = async (records, more) => {
        const {xml, workbook} = await save(records, more);
        return [(/ colorId="(\d+)"/.exec(xml) || [])[1], warningsOf(workbook)];
      };
      const lines = (color, flags = 0x696) => [record(0x23e, u16(flags, 0, 0, color, 0, 0, 0, 0, 0))];
      const OLD = {version: 0x500, globals: [record(0xe0, Buffer.alloc(16))]};
      const LOST = [['gridColors', 1]];
      expect(await linesOf(lines(12))).to.deep.equal(['12', []]);
      expect(await linesOf(lines(64))).to.deep.equal([undefined, []]);
      // the workbook has a color of its own at 12, which is almost green, and at 13, which is green
      const palette = record(0x92, u16(56), ...Array.from({length: 56}, (_, i) => u32({4: 0x01fe02, 5: 0x00ff00}[i] || 0)));
      const more = {globals: [X.font('Arial'), X.xf(), palette]};
      expect(await linesOf(lines(12), more)).to.deep.equal(['11', LOST]);
      expect(await linesOf(lines(13), more)).to.deep.equal(['11', []]);
      // the lines do not use it
      expect(await linesOf(lines(12, 0x6b6), more)).to.deep.equal([undefined, []]);
      const old = (low, high) => [record(0x23e, u16(0x96, 0, 0, low, high))];
      expect(await linesOf(old(0xfe01, 0x02), OLD)).to.deep.equal(['11', LOST]);
      expect(await linesOf(old(0xff00, 0), OLD)).to.deep.equal(['11', []]);
    });

    it('a damaged view of a user is a warning, and changes nothing', async () => {
      const {workbook, sheet} = await save([
        record(0x26, f64(0.5)),
        record(0x1aa, Buffer.alloc(48)),
        record(0x26, f64(3)),
        record(0x1ab, u16(1)),
      ]);
      expect(sheet.pageSetup.margins.left).to.equal(0.5);
      expect(warningsOf(workbook)).to.deep.equal([['customViews', 1]]);
    });

    it('the text that comes up over a link', async () => {
      const link = cat(u16(0, 0, 0, 0), Buffer.alloc(16), u32(2, 8, 4), Buffer.from('A1\0\0', 'utf16le'));
      const tip = record(0x800, u16(0x800, 0, 0, 0, 0), Buffer.from('Go there\0', 'utf16le'));
      const {sheet, xml} = await save([X.label(0, 0, 'here'), record(0x1b8, link), tip]);
      expect(sheet.getCell('A1').value).to.include({text: 'here', tooltip: 'Go there'});
      expect(xml).to.include('tooltip="Go there"');
    });

    describe('the exact colors of Excel 2007', () => {
      const color = (what, kind, value, tint = 0) => cat(u16(what, 20, kind, tint), u32(value), Buffer.alloc(8));
      const extension = (...props) => record(0x87d, u16(0x87d, 0), Buffer.alloc(8), u16(0, 0, 0, props.length), ...props);
      const formats = [X.xf({lines: [0, 0, 0]})];
      const sum = value => record(0x87c, u16(0x87c, 0), Buffer.alloc(8), u16(0, 1), u32(value));
      // MS-OSHARED 2.4.3
      const crc = bytes =>
        bytes.reduce((all, byte) => {
          let value = ((all >>> 24) ^ byte) << 24;
          for (let i = 0; i < 8; i++) value = value < 0 ? (value << 1) ^ 0xaf : value << 1;
          return ((all << 8) ^ (value & 0xffff)) >>> 0;
        }, 0);
      const good = sum(crc([...formats[0].subarray(4)]));
      const stops = [[1, 0x0000ff], [2, 0xff0000]].map(([, value], i) => cat(u16(2), u32(value), f64(i), f64(0)));
      const gradient = cat(u16(6, 4 + 48 + 44), u32(0), f64(90), f64(0), f64(0), f64(0), f64(0), u32(2), ...stops);

      it('are there: a color of the theme, a gradient and a deep indent', async () => {
        const props = [color(13, 3, 4, 16384), gradient, cat(u16(15, 6, 20)), cat(u16(14, 6, 2))];
        const {sheet} = await save([X.number(0, 0, 1)], {globals: [X.font('Arial'), ...formats, good, extension(...props)]});
        const {font, fill, alignment} = sheet.getCell('A1');
        expect(sheet.workbook.defaultFont).to.deep.equal(font);
        expect(font).to.deep.include({name: 'Arial', scheme: 'minor', color: {theme: 4, tint: 0.500015}});
        expect(fill).to.deep.equal({
          type: 'gradient',
          gradient: 'angle',
          degree: 90,
          stops: [{position: 0, color: {argb: 'FFFF0000'}}, {position: 1, color: {argb: 'FF0000FF'}}],
        });
        expect(alignment.indent).to.equal(20);
      });

      it('do not count if an old Excel changed the formats after that', async () => {
        const start = [X.font('Arial'), ...formats, sum(1), extension(color(13, 3, 4))];
        const {sheet} = await save([X.number(0, 0, 1)], {globals: start});
        expect(sheet.getCell('A1').font.color).to.equal(undefined);
      });

      it('the theme comes with them', async () => {
        const pack = async (inside, more = '') => {
          const zip = new JSZip();
          const start = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Mine">';
          zip.file('theme/theme/theme1.xml', `${start}<a:clrScheme name="x">${inside}</a:clrScheme></a:theme>${more}`);
          return zip.generateAsync({type: 'nodebuffer', compression: 'STORE'});
        };
        const bytes = await pack('');
        const theme = data => [record(0x896, u16(0x896, 0), Buffer.alloc(8), u32(0), data)];
        const one = await save([X.number(0, 0, 1)], {after: theme(bytes)});
        expect(one.workbook.warnings).to.deep.equal([]);
        expect(one.parts['xl/theme/theme1.xml']).to.include('name="Mine"');
        // the default one, that is a whole file
        const isDefault = async data => {
          const {workbook, parts} = await save([X.number(0, 0, 1)], {after: theme(data)});
          expect(warningsOf(workbook)).to.deep.equal([['theme', 1]]);
          expect(parts['xl/theme/theme1.xml']).to.include('name="Office Theme"').and.to.match(/<\/a:theme>\s*$/);
        };
        await isDefault(bytes.subarray(0, 60));
        // one byte is another one, and it is still XML or not
        const at = bytes.indexOf('Mine');
        await isDefault(Buffer.concat([bytes.subarray(0, at), Buffer.from('m'), bytes.subarray(at + 1)]));
        await isDefault(Buffer.concat([bytes.subarray(0, at), Buffer.from('<'), bytes.subarray(at + 1)]));
        // a whole package, with something else in it
        await isDefault(await pack('<a:dk1>'));
        await isDefault(await pack('', '<a:theme/>'));
        const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
        await isDefault(await pack(`<a:blip xmlns:r="${relationships}" r:embed="rId1"/>`));
      });

      it('the pictures of the theme come too, or its colors without them', async () => {
        const main = 'http://schemas.openxmlformats.org/drawingml/2006/main';
        const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
        const picture = '<a:blipFill><a:blip r:embed="rId1"><a:duotone/></a:blip><a:tile/></a:blipFill>';
        const xml = `<a:theme xmlns:a="${main}" xmlns:r="${office}" name="Paper"><a:clrScheme name="x"/><a:bgFillStyleLst>${picture}</a:bgFillStyleLst></a:theme>`;
        const saveWith = async change => {
          const zip = new JSZip();
          zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>');
          zip.file('theme/theme/theme1.xml', xml);
          zip.file('theme/theme/_rels/theme1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${office}/image" Target="../media/image1.jpeg"/></Relationships>`);
          zip.file('theme/media/image1.jpeg', 'a paper');
          if (change) change(zip);
          const data = await zip.generateAsync({type: 'nodebuffer'});
          return save([X.number(0, 0, 1)], {after: [record(0x896, u16(0x896, 0), Buffer.alloc(8), u32(0), data)]});
        };
        const {workbook, parts} = await saveWith();
        expect(warningsOf(workbook)).to.deep.equal([]);
        expect(parts['xl/theme/theme1.xml']).to.equal(xml);
        const [, target] = /Id="rId1"[^>]* Target="\.\.\/([^"]*)"/.exec(parts['xl/theme/_rels/theme1.xml.rels']);
        expect(parts[`xl/${target}`].toString()).to.equal('a paper');
        const damages = [
          zip => zip.remove('theme/media/image1.jpeg'),
          zip => zip.remove('theme/theme/_rels/theme1.xml.rels'),
          zip => zip.remove('[Content_Types].xml'),
          zip => zip.file('theme/theme/_rels/theme1.xml.rels', '<Relationships'),
        ];
        for (const damage of damages) {
          // eslint-disable-next-line no-await-in-loop
          const other = await saveWith(damage);
          expect(warningsOf(other.workbook)).to.deep.equal([['themePictures', 1]]);
          expect(other.parts['xl/theme/theme1.xml']).to.include('name="Paper"').and.to.include('<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>');
          expect(other.parts).to.not.have.property('xl/theme/_rels/theme1.xml.rels');
        }
        // the same rel two times is not two pictures
        const two = xml.replace(picture, `${picture}<a:blipFill/>${picture.replace('rId1', 'rId2')}`);
        const rel = (id, to) => `<Relationship Id="${id}" Type="${office}/image" Target="${to}"/>`;
        const rels = (...list) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.join('')}</Relationships>`;
        const saveTwo = (...list) =>
          saveWith(zip => {
            zip.file('theme/theme/theme1.xml', two);
            zip.file('theme/theme/_rels/theme1.xml.rels', rels(...list));
            zip.file('theme/other/image1.jpeg', 'a wall');
          });
        const once = await saveTwo(rel('rId1', '../media/image1.jpeg'), rel('rId1', '../media/image1.jpeg'));
        expect(warningsOf(once.workbook)).to.deep.equal([['themePictures', 1]]);
        expect(once.parts['xl/theme/theme1.xml'].match(/<a:solidFill>/g)).to.have.length(3);
        // two pictures with one name
        const both = await saveTwo(rel('rId1', '../media/image1.jpeg'), rel('rId2', '../other/image1.jpeg'));
        expect(warningsOf(both.workbook)).to.deep.equal([]);
        const targets = [...both.parts['xl/theme/_rels/theme1.xml.rels'].matchAll(/Target="\.\.\/([^"]*)"/g)];
        expect(targets.map(([, name]) => both.parts[`xl/${name}`].toString())).to.deep.equal(['a paper', 'a wall']);
      });

      it('a theme cannot take long', async () => {
        const main = 'http://schemas.openxmlformats.org/drawingml/2006/main';
        const zip = new JSZip();
        const blips = '<a:blipFill/>'.repeat(200000);
        zip.file('theme/theme/theme1.xml', `<a:theme xmlns:a="${main}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:clrScheme name="x"/><a:blipFill><a:blip r:embed="rId1"/></a:blipFill>${blips}</a:theme>`);
        const data = await zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
        const {workbook} = await save([X.number(0, 0, 1)], {after: [record(0x896, u16(0x896, 0), Buffer.alloc(8), u32(0), data.subarray(0, 8000)), record(0x87f, u16(0x87f, 0), Buffer.alloc(8), data.subarray(8000))]});
        expect(warningsOf(workbook)).to.deep.equal([['themePictures', 1]]);
      }).timeout(5000);
    });

    // a rule of Excel 2007
    const group = (id, ...range) => record(0x879, u16(0x879, 1, ...range), u16(1, 1 | (id << 1)), u16(...range), u16(1, ...range));
    const cf12 = ({kind, operator = 0, formulas = [], look = Buffer.alloc(0), flags = 0, priority, template, parameters = [], values = []}) => {
      const [one = Buffer.alloc(0), two = Buffer.alloc(0)] = formulas;
      const start = cat(u16(0x87a, 0), Buffer.alloc(8), u8(kind, operator), u16(one.length, two.length));
      const more = cat(u16(0), u8(flags), u16(priority, template), u8(16), Buffer.concat([u16(...parameters), Buffer.alloc(16)], 16));
      return record(0x87a, start, u32(look.length), look.length ? look : u16(0), one, two, more, ...values);
    };
    const rgb = value => cat(u32(2, value), f64(0));
    const limit = (kind, value) => (value === undefined ? cat(u8(kind), u16(0)) : cat(u8(kind), u16(0), f64(value)));

    it('scales, bars, icons and the highest of Excel 2007', async () => {
      const {workbook, sheet, parts} = await save([
        group(1, 0, 9, 0, 0),
        cf12({
          kind: 3,
          priority: 4,
          template: 2,
          values: [u16(0), u8(0, 2, 2, 1), limit(2), f64(0), limit(5, 50), f64(1), f64(0), rgb(0x0000ff), f64(1), rgb(0x00ff00)],
        }),
        group(2, 0, 9, 1, 1),
        cf12({kind: 5, priority: 1, template: 5, look: Buffer.alloc(6), values: [u16(4), u8(0, 3), u16(10)], parameters: [3, 10]}),
      ]);
      expect(workbook.warnings).to.deep.equal([]);
      const rules = sheet.conditionalFormattings;
      expect(rules.map(({ref}) => ref)).to.deep.equal(['B1:B10', 'A1:A10']);
      expect(rules[0].rules[0]).to.include({type: 'top10', rank: 10, percent: true, bottom: false});
      expect(plain(rules[1].rules[0])).to.deep.include({type: 'colorScale', color: [{argb: 'FFFF0000'}, {argb: 'FF00FF00'}]});
      expect(parts['xl/worksheets/sheet1.xml']).to.include('<cfvo type="percentile" val="50"/>');
    });
  });

  describe('hostile files', () => {
    const failure = async (bytes, megabytes) => {
      const before = process.env.OXCEL_MAX_UNPACKED_MB;
      try {
        process.env.OXCEL_MAX_UNPACKED_MB = megabytes;
        await load(bytes);
      } catch (error) {
        return error.message;
      } finally {
        if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
        else process.env.OXCEL_MAX_UNPACKED_MB = before;
      }
      return 'no error';
    };

    it('a small picture that is huge when unpacked', async () => {
      const packed = zlib.deflateSync(Buffer.alloc(60 << 20));
      // a record has at most 8224 bytes, and the next one goes on
      const [start, ...rest] = [0, 1, 2, 3, 4, 5, 6, 7].map(i => packed.subarray(i * 8000, i < 7 ? i * 8000 + 8000 : undefined));
      const head = cat(Buffer.alloc(16), u32(60 << 20, 0, 0, 90, 90, 9000, 9000, packed.length), u8(0, 254));
      const all = X.pictures([{kind: 0xf01a, instance: 0x3d4, data: cat(head, packed)}]).subarray(4);
      const first = all.subarray(0, all.length - packed.length + start.length);
      const globals = [X.font('Arial'), X.xf(), record(0xeb, first), ...rest.map(piece => record(0x3c, piece))];
      expect(await failure(X.file([X.number(0, 0, 1)], {globals}), 40)).to.match(/^The file needs \d+ MB more when unpacked, and the limit is 40 MB/);
      expect(await failure(X.file([X.number(0, 0, 1)], {globals}), 400)).to.equal('no error');
    });

    it('groups in groups in groups', async () => {
      let group = X.art(0xf004, 0, 15, X.art(0xf00a, 1, 2, u32(1025, 0xa00)));
      for (let i = 0; i < 900; i++) group = X.art(0xf003, 0, 15, group);
      const {workbook} = await save([record(0xec, X.art(0xf002, 0, 15, group))]);
      expect(workbook.worksheets).to.have.length(1);
    });

    it('rules for very many ranges take little time', async () => {
      const ranges = Array.from({length: 1000}, (_, i) => u16(i, i, 0, 0));
      const group = i => record(0x1b0, u16(1, i << 1, 0, 999, 0, 0), u16(1000), ...ranges);
      const tokens = cat(u8(0x4c), u16(0, 0xc000));
      const rule = record(0x1b1, u8(2, 0), u16(tokens.length, 0), u32(0), u16(0), tokens);
      const start = Date.now();
      const message = await failure(X.file(Array.from({length: 800}, (_, i) => cat(group(i), rule))), 100);
      expect(message).to.match(/the limit is 100 MB|no error/);
      expect(Date.now() - start).to.be.below(8000);
    });
  });

  describe('filters and the page of LibreOffice', () => {
    let files;
    before(async () => {
      files = await roundTrip('page');
    });

    it('there is nothing to warn about', () => {
      expect(files.workbook.warnings).to.deep.equal([]);
    });

    it('breaks, titles, headers and the area to print', () => {
      const look = workbook => {
        const {headerFooter, pageSetup} = workbook.getWorksheet('Print');
        const {margins, printArea, printTitlesRow, printTitlesColumn, orientation, paperSize, fitToHeight} = pageSetup;
        const {horizontalCentered, showRowColHeaders} = pageSetup;
        return {
          header: headerFooter.oddHeader,
          margins,
          setup: {printArea, printTitlesRow, printTitlesColumn, orientation, paperSize, fitToHeight},
          options: {horizontalCentered, showRowColHeaders},
        };
      };
      const expected = look(files.original);
      expect(expected.setup.printTitlesColumn).to.equal('A:B');
      expect(look(files.workbook)).to.deep.equal(expected);
      expect(look(files.saved)).to.deep.equal(expected);
      const breaksOf = parts => find(parts['xl/worksheets/sheet3.xml'], 'rowBreaks').match(/<brk id="\d+"/g);
      expect(breaksOf(files.originalParts)).to.have.length(2);
      expect(breaksOf(files.parts)).to.deep.equal(breaksOf(files.originalParts));
    });

    it('the new file has the criteria of the filters, the breaks of columns and the password', () => {
      [1, 2].forEach(i => {
        const [old, now] = [files.originalParts, files.parts].map(parts => parts[`xl/worksheets/sheet${i}.xml`]);
        expect(find(now, 'sheetPr')).to.include('filterMode="1"');
        // LibreOffice wrote only the first value of the list with `a` and `b`
        const valuesOf = xml => find(xml, 'autoFilter').match(/(ref|colId|val|and|blank)="[^"]*"/g);
        expect(valuesOf(now)).to.deep.equal(valuesOf(old).filter(value => value !== 'val="b"'));
      });
      const [old, now] = [files.originalParts, files.parts].map(parts => parts['xl/worksheets/sheet3.xml']);
      expect(find(old, 'sheetProtection')).to.include('password="DAA7"');
      expect(find(now, 'sheetProtection')).to.include('password="DAA7"');
      const breaksOf = xml => find(xml, 'colBreaks').match(/<brk id="\d+"/g);
      expect(breaksOf(old)).to.have.length(2);
      expect(breaksOf(now)).to.deep.equal(breaksOf(old));
    });

    it('the new file has the properties that the user made', () => {
      const valueOf = (parts, name) => (new RegExp(`name="${name}"><vt:\\w+>([^<]*)<`).exec(parts['docProps/custom.xml']) || [])[1];
      ['Checked', 'Num'].forEach(name => {
        expect(valueOf(files.originalParts, name)).to.be.a('string');
        expect(valueOf(files.parts, name)).to.equal(valueOf(files.originalParts, name));
      });
      expect(files.parts['_rels/.rels']).to.include('docProps/custom.xml');
      expect(files.parts['[Content_Types].xml']).to.include('/docProps/custom.xml');
    });

    it('title, author and the properties of the user', () => {
      ['title', 'subject', 'creator', 'keywords', 'description'].forEach(name => {
        expect(files.workbook[name]).to.equal(files.original[name]);
        expect(files.saved[name]).to.equal(files.original[name]);
      });
    });
  });
});
