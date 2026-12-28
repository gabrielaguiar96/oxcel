// The pictures in the header and footer of a sheet of an .xls. LibreOffice does not write them, so they
// are here as records.
const JSZip = require('jszip');
const X = require('./xls-file');
const C = require('./chart-records');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record, art} = X;

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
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
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
const attributesOf = tag => Object.fromEntries(Array.from(tag.matchAll(/ ([\w:]+)="([^"]*)"/g), ([, name, value]) => [name, value]));
const relsOf = (parts, name) =>
  Array.from((parts[name.replace(/([^/]*)$/, '_rels/$1.rels')] || '').matchAll(/<Relationship [^>]*>/g), ([tag]) => attributesOf(tag));
const follow = (parts, name, id) => {
  const {Target} = relsOf(parts, name).find(({Id}) => Id === id);
  return `xl/${Target.replace('../', '')}`;
};

// The pictures of the header of a sheet: [{id, size, title, looks, bytes}]
const imagesOf = (parts, name) => {
  const [tag] = /<legacyDrawingHF[^>]*>/.exec(parts[name]) || [];
  if (!tag) return [];
  const vml = follow(parts, name, attributesOf(tag)['r:id']);
  return Array.from(parts[vml].matchAll(/(<v:shape [^>]*>)(<v:imagedata [^>]*>)/g), ([, shape, image]) => {
    const {id, style} = attributesOf(shape);
    const {'o:relid': rel, 'o:title': title, ...looks} = attributesOf(image);
    const [, width, height] = /width:([\d.]+)pt;height:([\d.]+)pt/.exec(style);
    return {id, size: [+width, +height], title, looks, bytes: parts[follow(parts, vml, rel)]};
  });
};

const wide = text => Buffer.from(`${text}\0`, 'utf16le');
const png = last => cat(Buffer.from('89504e470d0a1a0a', 'hex'), u8(1, 2, 3, 4, last));
const blip = last => ({kind: 0xf01e, instance: 0x6e0, data: cat(Buffer.alloc(16), u8(255), png(last))});
// the pictures of all the headers. The same as those of the shapes, but for the record
const groupOf = (...lasts) => X.pictures(lasts.map(blip)).subarray(4);
const BAR = C.group(0x1017, u16(0, 150, 0));
const FIRST = 0;
const NEXT = 4;
const part = (bytes, flags) => record(0x866, u16(0x866, 0), Buffer.alloc(8), u8(flags, 0), bytes);
const group = (...lasts) => part(groupOf(...lasts), 2);
const props = values =>
  art(
    0xf00b,
    values.length,
    3,
    ...values.map(([id, value]) => (Buffer.isBuffer(value) ? cat(u16(id | 0x8000), u32(value.length)) : cat(u16(id), u32(value)))), // eslint-disable-line no-bitwise
    ...values.map(([, value]) => (Buffer.isBuffer(value) ? value : u8()))
  );
const imageOf = (place, number, {size = [100, 40], more = [], flags = 0xa00} = {}) =>
  art(0xf004, 0, 15, art(0xf00a, 75, 2, u32(3074, flags)), props([[260, number], ...more, [896, wide(place)]]), size && art(0xf010, 0, 0, u32(...size)));
const sheetOf = (...images) => {
  const root = art(0xf004, 0, 15, art(0xf009, 0, 1, u32(0, 0, 0, 0)), art(0xf00a, 0, 2, u32(3072, 5)));
  return art(0xf002, 0, 15, art(0xf008, 1, 0, u32(images.length + 1, 3074)), art(0xf003, 0, 15, root, ...images));
};
const header = (...images) => part(sheetOf(...images), 1);
const text = (kind, value) => record(kind, X.text16(value));

const fileOf = (sheets, globals = [group(1, 2)]) =>
  X.container({
    Workbook: X.stream({
      sheets: sheets.map((records, i) => (Array.isArray(records) ? {name: `Sheet${i + 1}`, records: [X.number(0, 0, 1), ...records]} : records)),
      globals: [X.font('Arial'), X.xf(), ...globals],
    }),
  });
const save = async (bytes, options, change = () => {}) => {
  const workbook = await load(bytes, options);
  change(workbook);
  const saved = await workbook.xlsx.writeBuffer();
  const again = await load(saved);
  expect(warningsOf(again)).to.deep.equal([]);
  return {workbook, parts: await partsOf(saved), partsAgain: await partsOf(await again.xlsx.writeBuffer())};
};
const sheetName = number => `xl/worksheets/sheet${number}.xml`;
const SHORT = {size: [75, 30], title: '', looks: {}};

(engine && engine.name === 'rust' ? describe : describe.skip)('the images in the headers of an .xls', () => {
  it('have their place, size, name and looks', async () => {
    const looks = [[256, 6554], [257, 1], [258, 2], [259, 3], [264, 19661], [265, 22938], [319, 0x40004], [261, wide('A logo & more')]];
    const bytes = fileOf([[text(0x14, '&L&G&CMiddle'), text(0x15, '&R&G'), header(imageOf('LH', 2, {more: looks, size: [933, 68]}), imageOf('RF', 1))]]);
    const {workbook, parts, partsAgain} = await save(bytes);
    expect(warningsOf(workbook)).to.deep.equal([]);
    for (const all of [parts, partsAgain]) {
      expect(imagesOf(all, sheetName(1))).to.deep.equal([
        {
          id: 'LH',
          size: [699.75, 51],
          title: 'A logo &amp; more',
          looks: {croptop: '6554f', cropbottom: '1f', cropleft: '2f', cropright: '3f', gain: '19661f', blacklevel: '22938f', grayscale: 't'},
          bytes: png(2),
        },
        {id: 'RF', ...SHORT, bytes: png(1)},
      ]);
      expect(all[sheetName(1)]).to.contain('<oddHeader>&amp;L&amp;G&amp;CMiddle</oddHeader><oddFooter>&amp;R&amp;G</oddFooter>');
      expect(all['[Content_Types].xml']).to.match(/vmlDrawing/);
    }
  });

  it('are those of the first and even pages too', async () => {
    const names = ['LHFIRST', 'CFEVEN', 'chfirst'];
    const {workbook, parts} = await save(fileOf([[header(...names.map(name => imageOf(name, 1)))]]));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(imagesOf(parts, sheetName(1)).map(({id}) => id)).to.deep.equal(['LHFIRST', 'CFEVEN', 'CHFIRST']);
    // the same picture is once in the file
    expect(Object.keys(parts).filter(name => /media\/./.test(name))).to.have.length(1);
  });

  it('are not mixed with those of another sheet, nor with the pictures of the shapes', async () => {
    const shape = X.drawing([{props: [[260, 1]], anchor: [2, 1, 0, 1, 0, 3, 0, 5, 0], object: X.object(8, 1)}]);
    const bytes = fileOf([[shape, header(imageOf('LH', 1))], [], [header(imageOf('LH', 2))]], [X.pictures([blip(7), blip(8)]), group(1, 2)]);
    const {workbook, parts, partsAgain} = await save(bytes);
    expect(warningsOf(workbook)).to.deep.equal([]);
    for (const all of [parts, partsAgain]) {
      expect([1, 2, 3].map(i => imagesOf(all, sheetName(i)).map(image => image.bytes))).to.deep.equal([[png(1)], [], [png(2)]]);
    }
    const [image, ...others] = workbook.worksheets[0].getImages();
    expect(others).to.deep.equal([]);
    expect(workbook.getImage(image.imageId).buffer.equals(png(7))).to.equal(true);
  });

  it('live with the notes and controls of their sheet, that have a VML too', async () => {
    const button = {type: 201, anchor: [2, 1, 0, 1, 0, 3, 0, 5, 0], object: X.object(7, 1), text: X.boxText('Go')};
    const {workbook, parts, partsAgain} = await save(fileOf([[X.drawing([button]), header(imageOf('CH', 1))]]), undefined, ({worksheets: [sheet]}) => {
      sheet.getCell('B2').note = 'A note';
    });
    expect(warningsOf(workbook)).to.deep.equal([]);
    for (const all of [parts, partsAgain]) {
      const [, own] = /<legacyDrawing r:id="([^"]*)"/.exec(all[sheetName(1)]);
      const vml = all[follow(all, sheetName(1), own)];
      expect(vml).to.contain('ObjectType="Note"').and.to.contain('ObjectType="Button"').and.to.not.contain('id="CH"');
      expect(imagesOf(all, sheetName(1))).to.deep.equal([{id: 'CH', ...SHORT, bytes: png(1)}]);
    }
  });

  it('may be in many records', async () => {
    const [pictures, sheet] = [groupOf(1, 2), sheetOf(imageOf('LH', 2), imageOf('CH', 1))];
    const cut = (bytes, size, flag) =>
      Array.from({length: Math.ceil(bytes.length / size)}, (_, i) => part(bytes.subarray(i * size, (i + 1) * size), flag + (i ? NEXT : FIRST)));
    for (const size of [7, 50]) {
      const {workbook, parts} = await save(fileOf([cut(sheet, size, 1)], cut(pictures, size, 2)));
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(imagesOf(parts, sheetName(1)).map(({bytes}) => bytes)).to.deep.equal([png(2), png(1)]);
    }
    // or go on in the usual one
    const [start, end] = [part(sheet.subarray(0, 60), 1), record(0x3c, sheet.subarray(60))];
    const {workbook, parts} = await save(fileOf([[start, end]]));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(imagesOf(parts, sheetName(1))).to.have.length(2);
  });

  it('are in a sheet that is only a chart', async () => {
    const chart = {name: 'Big', kind: 2, bof: 0x20, records: [text(0x14, '&L&G'), ...C.chart({groups: [BAR], list: [C.series(0)]}), header(imageOf('LH', 2))]};
    const {workbook, parts, partsAgain} = await save(fileOf([[header(imageOf('LH', 1))], chart]));
    // the chart has links to cells that are not here
    expect(warningsOf(workbook).map(([feature]) => feature)).to.deep.equal(['chartParts']);
    for (const all of [parts, partsAgain]) {
      const name = Object.keys(all).find(one => /^xl\/chartsheets\/[^/]*\.xml$/.test(one));
      expect(all[name]).to.match(/<drawing [^>]*><legacyDrawingHF [^>]*>/);
      expect(imagesOf(all, name)).to.deep.equal([{id: 'LH', ...SHORT, bytes: png(2)}]);
      expect(imagesOf(all, sheetName(1))).to.deep.equal([{id: 'LH', ...SHORT, bytes: png(1)}]);
    }
  });

  it('are in a sheet with macros of Excel 4.0 and in a dialog', async () => {
    const inside = number => [text(0x14, '&L&G'), header(imageOf('LH', number))];
    const macros = {name: 'Macro1', kind: 1, bof: 0x40, records: [X.number(0, 0, 1), ...inside(1)]};
    const dialog = {name: 'Dialog1', records: [record(0x81, u16(0x4d1)), ...inside(2)]};
    const workbook = await load(fileOf([[], macros, dialog]));
    expect(warningsOf(workbook)).to.deep.equal([]);
    const saved = await workbook.xlsx.writeBuffer({macros: true});
    const again = await (await load(saved)).xlsx.writeBuffer({macros: true});
    for (const parts of [await partsOf(saved), await partsOf(again)]) {
      expect(imagesOf(parts, 'xl/macrosheets/sheet1.xml')).to.deep.equal([{id: 'LH', ...SHORT, bytes: png(1)}]);
      const name = Object.keys(parts).find(one => /^xl\/dialogsheets\/[^/]*\.xml$/.test(one));
      expect(imagesOf(parts, name)).to.deep.equal([{id: 'LH', ...SHORT, bytes: png(2)}]);
    }
  });

  it('go to a copy of their sheet', async () => {
    const {workbook, parts, partsAgain} = await save(fileOf([[text(0x14, '&L&G'), header(imageOf('LH', 1))]]), undefined, book => {
      book.addWorksheet('Copy').model = {...book.worksheets[0].model, name: 'Copy'};
    });
    expect(workbook.worksheets).to.have.length(2);
    for (const all of [parts, partsAgain]) {
      const sheets = Object.keys(all).filter(name => /^xl\/worksheets\/[^/]*\.xml$/.test(name));
      expect(sheets.map(name => imagesOf(all, name))).to.deep.equal([1, 2].map(() => [{id: 'LH', ...SHORT, bytes: png(1)}]));
    }
  });

  it('keep their shape or not, as in the file', async () => {
    const locks = [[], [[127, 0x800080]], [[127, 0x800000]]];
    const {parts} = await save(fileOf(locks.map(more => [header(imageOf('LH', 1, {more}))])));
    const said = Object.keys(parts)
      .filter(name => /HF[^/]*\.vml$/.test(name))
      .map(name => (/<o:lock [^>]*rotation[^>]*>/.exec(parts[name])[0].match(/aspectratio="f"/) || []).length);
    expect(said).to.deep.equal([0, 0, 1]);
  });

  it('go away with their sheet, and with ignoreNodes', async () => {
    const bytes = fileOf([[header(imageOf('LH', 1))], []]);
    // the pictures stay in the workbook, as those of the cells do
    const has = ({parts}) => Object.keys(parts).some(name => /HF/.test(name));
    expect(has(await save(bytes))).to.equal(true);
    expect(has(await save(bytes, undefined, workbook => workbook.removeWorksheet(1)))).to.equal(false);
    expect(has(await save(bytes, {ignoreNodes: ['legacyDrawingHF']}))).to.equal(false);
  });

  describe('damaged and hostile files', () => {
    const lost = async (sheet, globals) => {
      const {workbook, parts} = await save(fileOf([sheet], globals));
      return [warningsOf(workbook), imagesOf(parts, sheetName(1)).map(({id}) => id)];
    };

    it('one that is not good is in the warnings, and the others are there', async () => {
      const good = imageOf('LH', 1);
      const bad = {
        'a picture that is not there': imageOf('CH', 3),
        'no picture': imageOf('CH', 0),
        'a name of no place': imageOf('Logo', 1),
        'the same place': imageOf('LH', 2),
        'no size': imageOf('CH', 1, {size: undefined}).subarray(0, -16),
        'a size of nothing': imageOf('CH', 1, {size: [0, 10]}),
        'a size below nothing': imageOf('CH', 1, {size: [10, 0xffffffff]}),
        'a size of more than all': imageOf('CH', 1, {size: [10, 0x7fffffff]}),
      };
      for (const [name, image] of Object.entries(bad)) {
        expect(await lost([header(good, image)]), name).to.deep.equal([[['headerImages', 1]], ['LH']]);
      }
      // one that the user took away
      expect(await lost([header(good, imageOf('CH', 1, {flags: 0xa08}))])).to.deep.equal([[], ['LH']]);
      expect(await lost([header()])).to.deep.equal([[], []]);
    });

    it('a sheet that starts in the middle, and a file without the pictures', async () => {
      expect(await lost([part(Buffer.alloc(100, 9), NEXT + 1)])).to.deep.equal([[['headerImages', 1]], []]);
      expect(await lost([header(imageOf('LH', 1))], [])).to.deep.equal([[['headerImages', 1]], []]);
      expect(await lost([record(0x866, u16(0x866))])).to.deep.equal([[], []]);
    });

    it('a record that is cut anywhere does not stop the file', async () => {
      const [pictures, sheet] = [groupOf(1), sheetOf(imageOf('LH', 1))];
      for (let size = 0; size < sheet.length; size += 3) {
        const [warnings, images] = await lost([part(sheet.subarray(0, size), 1)]);
        expect(warnings.map(([feature]) => feature), `${size} bytes with ${images.length}`).to.deep.equal(size ? ['headerImages'] : []);
      }
      for (let size = 0; size < pictures.length; size += 7) {
        const [warnings, images] = await lost([header(imageOf('LH', 1))], [part(pictures.subarray(0, size), 2)]);
        expect([warnings, images], `${size} bytes`).to.deep.equal([[['headerImages', 1]], []]);
      }
      // a picture with less than it had is not that picture
      const two = groupOf(1, 2);
      for (let less = 1; less <= png(2).length + 1; less++) {
        const {workbook, parts} = await save(fileOf([[header(imageOf('LH', 1), imageOf('RF', 2))]], [part(two.subarray(0, -less), 2)]));
        expect(warningsOf(workbook), `${less} bytes less`).to.deep.equal([['headerImages', 1]]);
        expect(imagesOf(parts, sheetName(1)).map(({bytes}) => bytes)).to.deep.equal([png(1)]);
      }
    });

    it('many sheets with the same picture have it once', async () => {
      const sheets = Array.from({length: 300}, () => [header(imageOf('LH', 1), imageOf('RF', 1))]);
      const {parts} = await save(fileOf(sheets));
      expect(Object.keys(parts).filter(name => /media\/./.test(name))).to.have.length(1);
      expect(Object.keys(parts).filter(name => /HF[^/]*\.vml$/.test(name))).to.have.length(300);
    });
  });
});
