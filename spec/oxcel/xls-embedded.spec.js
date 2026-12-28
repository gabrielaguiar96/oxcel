// The documents of other programs in a sheet of an .xls, and its ActiveX controls: the .xlsx that comes
// out has the same bytes, and says as much about them.
//
// data/xls/embedded.xlsx was made by hand, and LibreOffice made the .xls of it. LibreOffice writes no
// ActiveX controls, so those are here as records.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');
const cfb = require('./cfb');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat} = X;
const DATA = path.join(__dirname, 'data/xls');

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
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
const attributesOf = tag => Object.fromEntries(Array.from((tag || '').matchAll(/ ([\w:]+)="([^"]*)"/g), ([, name, value]) => [name, value]));
const find = (text, tag) => (new RegExp(`<${tag}[ />][^>]*>`).exec(text) || [])[0];
// the part that a part of the file links to
const follow = (parts, name, id) => {
  const rels = parts[name.replace(/([^/]*)$/, '_rels/$1.rels')] || '';
  const rel = Array.from(rels.matchAll(/<Relationship [^>]*>/g), ([tag]) => attributesOf(tag)).find(({Id}) => Id === id);
  return rel && {type: rel.Type, name: path.posix.join(path.posix.dirname(name), rel.Target)};
};
const SHEET = 'xl/worksheets/sheet1.xml';

const save = async (bytes, change = () => {}) => {
  const workbook = await load(bytes);
  change(workbook);
  const saved = await workbook.xlsx.writeBuffer();
  const parts = await partsOf(saved);
  const again = await load(saved);
  return {workbook, parts, sheet: parts[SHEET], again, partsAgain: await partsOf(await again.xlsx.writeBuffer())};
};

// a file and the documents in it. Each folder may have the number of its program
const CHECK_BOX = '401dd28b42ecce119e0d00aa006002f3';
const WORKBOOK = '2008020000000000c000000000000046';
const png = (last = 5) => cat(Buffer.from('89504e470d0a1a0a', 'hex'), u8(1, 2, 3, 4, last));
const pictures = X.pictures([5, 6].map(last => ({kind: 0xf01e, instance: 0x6e0, data: cat(Buffer.alloc(16), u8(255), png(last))})));
const fileOf = (shapes, streams = {}, programs = {}, links = [], more = {}) => {
  const sheets = [{name: 'Sheet1', records: [X.number(0, 0, 1), X.drawing(shapes)], ...more}];
  if (more.kind) sheets.push({name: 'Data', records: [X.number(0, 0, 1)]});
  const bytes = X.container({Workbook: X.stream({sheets, globals: [X.font('Arial'), X.xf(), pictures, ...links]}), ...streams});
  Object.entries(programs).forEach(([name, program]) => {
    Buffer.from(program, 'hex').copy(bytes, bytes.lastIndexOf(cat(Buffer.from(name, 'utf16le'), u16(0))) + 80);
  });
  return bytes;
};

const part = (kind, ...data) => {
  const bytes = cat(...data);
  return cat(u16(kind, bytes.length), bytes);
};
const even = bytes => (bytes.length % 2 ? cat(bytes, u8(0)) : bytes);
const formula = tokens => {
  const bytes = even(cat(u16(tokens.length), u32(0), tokens));
  return cat(u16(bytes.length), bytes);
};
// where the object is: `rest` is its number, or its place among the controls
const placeOf = (name, ...rest) => {
  const letters = name && (/^[\0-\xff]*$/.test(name) ? cat(u8(0), Buffer.from(name, 'latin1')) : cat(u8(1), Buffer.from(name, 'utf16le')));
  const bytes = even(cat(u16(5), u32(0), u8(2), u32(0), u8(3, name.length, 0), letters || u8()));
  return cat(u16(bytes.length), bytes, ...rest);
};
const object = (id, flags, place, {format = 2, flags: own} = {}) =>
  X.object(8, id, {flags: own, more: [part(7, u16(format)), part(8, u16(flags)), part(9, place)]});
const wide = text => Buffer.from(`${text}\0`, 'utf16le');
const anchor = [2, 1, 512, 2, 128, 3, 0, 6, 0];
const props = [[260, 1], [896, wide('CheckBox1')]];
const DOCUMENT = {WordDocument: Buffer.alloc(5000, 1), Data: Buffer.alloc(100, 2), ObjectPool: {_1: {Contents: Buffer.from('one more')}}};
const flat = (folder, before = '') =>
  Object.keys(folder).reduce(
    (all, name) =>
      Object.assign(all, Buffer.isBuffer(folder[name]) ? {[before + name]: folder[name]} : flat(folder[name], `${before + name}/`)),
    {}
  );
const expectSame = (bytes, expected) => {
  const {files} = cfb(bytes);
  expect(Object.keys(files).sort()).to.deep.equal(Object.keys(expected).sort());
  Object.keys(expected).forEach(name => expect(files[name].equals(expected[name]), name).to.equal(true));
};

(engine && engine.name === 'rust' ? describe : describe.skip)('what other programs have in an .xls', () => {
  it('a document in a file of LibreOffice is the same as in the original', async () => {
    const original = await partsOf(fs.readFileSync(path.join(DATA, 'embedded.xlsx')));
    const {workbook, parts, sheet, again, partsAgain} = await save(fs.readFileSync(path.join(DATA, 'embedded.xls')));
    expect(workbook.warnings).to.deep.equal([]);
    expect(again.warnings).to.deep.equal([]);
    const [mine, theirs] = [sheet, original[SHEET]].map(text => attributesOf(find(text, 'oleObject')));
    expect(theirs.progId).to.equal('Excel.Sheet.8');
    expect(mine.progId).to.equal(theirs.progId);
    const NAME = 'xl/embeddings/oleObject1.bin';
    expect(follow(parts, SHEET, mine['r:id']).name).to.equal(NAME);
    const {files, abouts} = cfb(original[NAME]);
    expect(Object.keys(files)).to.include('Workbook');
    expectSame(parts[NAME], files);
    expectSame(partsAgain[NAME], files);
    expect(cfb(parts[NAME]).abouts).to.have.all.keys(Object.keys(abouts));
    // the workbook in the workbook
    const inside = await load(X.container({Workbook: cfb(parts[NAME]).files.Workbook}));
    expect(inside.getWorksheet('Inside').getCell('A1').value).to.equal(42);
  });

  it('a document in a sheet with macros is only a picture, with a warning', async () => {
    const shape = {props, anchor, object: object(3, 1, placeOf('Word.Document.8', u32(0xa1b2)), {flags: 0x6011})};
    const bytes = fileOf([shape], {MBD0000A1B2: DOCUMENT}, {MBD0000A1B2: WORKBOOK}, [], {kind: 1, bof: 0x40});
    const workbook = await load(bytes);
    expect(warningsOf(workbook)).to.deep.equal([['embeddedObjects', 1]]);
    const parts = await partsOf(await workbook.xlsx.writeBuffer({macros: true}));
    const names = Object.keys(parts);
    expect(names.filter(name => /embeddings|vmlDrawing/.test(name))).to.deep.equal([]);
    const drawing = names.find(name => /drawings\/drawing\d+\.xml$/.test(name));
    expect(parts[drawing]).to.include('<xdr:pic');
    const sheet = names.find(name => /macrosheets\/[^/]*\.xml$/i.test(name));
    expect(parts[sheet]).to.include('<drawing ');
    expect(parts[sheet]).not.to.include('oleObject');
  });

  it('a document has its bytes, its program, its picture and its place', async () => {
    const shape = {props: [...props, [897, wide('A letter')], [258, 6554]], anchor, object: object(3, 0x209, placeOf('Word.Document.8', u32(0xa1b2)), {flags: 0x6010})};
    const {workbook, parts, sheet, again, partsAgain} = await save(fileOf([shape], {MBD0000A1B2: DOCUMENT}, {MBD0000A1B2: WORKBOOK}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    expect(workbook.worksheets[0].getImages()).to.have.length(0);
    for (const [all, text] of [[parts, sheet], [partsAgain, partsAgain[SHEET]]]) {
      const {'r:id': id, ...about} = attributesOf(find(text, 'oleObject'));
      expect(about).to.deep.equal({progId: 'Word.Document.8', dvAspect: 'DVASPECT_ICON', autoLoad: '1', shapeId: '1027'});
      const file = follow(all, SHEET, id);
      expect(file.type).to.match(/\/relationships\/oleObject$/);
      expectSame(all[file.name], flat(DOCUMENT));
      const {'r:id': picture, ...more} = attributesOf(find(text, 'objectPr'));
      expect(more).to.deep.equal({locked: '0', defaultSize: '0', altText: 'A letter'});
      expect(all[follow(all, SHEET, picture).name].equals(png())).to.equal(true);
      expect(text).to.match(/<from><xdr:col[^>]*>1<\/xdr:col>.*<to><xdr:col[^>]*>3<\/xdr:col>/);
      // Excel 2007 reads only this one
      expect(text).to.contain(`<mc:Fallback><oleObject progId="Word.Document.8" dvAspect="DVASPECT_ICON" autoLoad="1" shapeId="1027" r:id="${id}"/></mc:Fallback>`);
      const [vmlName] = Object.keys(all).filter(name => /\.vml$/.test(name));
      const vml = all[vmlName];
      expect(attributesOf(find(vml, 'v:shape'))).to.include({id: '_x0000_s1027', type: '#_x0000_t75', alt: 'A letter'});
      const image = attributesOf(find(vml, 'v:imagedata'));
      expect(image.cropleft).to.equal('6554f');
      expect(all[follow(all, vmlName, image['o:relid']).name].equals(png())).to.equal(true);
      expect(vml).to.contain('<x:ClientData ObjectType="Pict">').and.to.contain('<x:Locked>False</x:Locked>').and.to.contain('<x:CF>Pict</x:CF><x:AutoPict/></x:ClientData>');
      expect(all['xl/drawings/drawing1.xml']).to.contain('<a14:compatExt spid="_x0000_s1027"/>');
      expect(all['[Content_Types].xml']).to.contain('vnd.openxmlformats-officedocument.oleObject');
    }
    // the number of the program
    expect(parts['xl/embeddings/oleObject1.bin'].includes(Buffer.from(WORKBOOK, 'hex'))).to.equal(true);
  });

  it('its picture has the same light and colors', async () => {
    const imageOf = async more => {
      const {parts} = await save(fileOf([{props: [...props, ...more], anchor, object: object(1, 1, placeOf('A.B', u32(1)))}], {MBD00000001: DOCUMENT}));
      const {'o:relid': _id, 'o:title': _title, ...looks} = attributesOf(find(parts[Object.keys(parts).find(name => /\.vml$/.test(name))], 'v:imagedata'));
      return looks;
    };
    expect(await imageOf([])).to.deep.equal({});
    expect(await imageOf([[264, 65536], [265, 0], [263, 0xffffffff]])).to.deep.equal({});
    expect(await imageOf([[256, 1], [257, 2], [259, 3], [264, 19661], [265, 22938], [263, 0x0000ff]])).to.deep.equal({
      croptop: '1f',
      cropbottom: '2f',
      cropright: '3f',
      gain: '19661f',
      blacklevel: '22938f',
      chromakey: '#ff0000',
    });
    expect(await imageOf([[319, 0x40004]])).to.deep.equal({grayscale: 't'});
    expect(await imageOf([[319, 0x20002]])).to.deep.equal({bilevel: 't'});
  });

  it('the name of a program may be in the document only', async () => {
    const text = value => cat(u32(value.length + 1), Buffer.from(`${value}\0`, 'latin1'));
    const nameIn = async (format, name) => {
      const inside = {'\u0001CompObj': cat(Buffer.alloc(28), text('For the user'), format, name), Contents: Buffer.from('x')};
      const {sheet, again} = await save(fileOf([{props, anchor, object: object(1, 1, placeOf('', u32(1)))}], {MBD00000001: inside}));
      expect(warningsOf(again)).to.deep.equal([]);
      return attributesOf(find(sheet, 'oleObject')).progId;
    };
    expect(await nameIn(text('Biff8'), text('Excel.Sheet.8'))).to.equal('Excel.Sheet.8');
    expect(await nameIn(u32(0xffffffff, 3), text('Paint.Picture'))).to.equal('Paint.Picture');
    expect(await nameIn(u32(0), text('Package'))).to.equal('Package');
    expect(await nameIn(u32(0), u32(0))).to.equal(undefined);
    expect(await nameIn(u32(0xfffffff0), u32(5))).to.equal(undefined);
    expect(await nameIn(u32(0), text('no\u0002name'))).to.equal(undefined);
  });

  it('ActiveX controls have their data, their cells and their picture', async () => {
    const data = ['the first one', 'and one more of them'].map(text => cat(Buffer.from(CHECK_BOX, 'hex'), Buffer.from(text)));
    const A5 = formula(cat(u8(0x24), u16(4, 0)));
    const list = formula(cat(u8(0x25), u16(1, 3, 1, 1)));
    const shapes = [
      {props, anchor, object: object(1, 0x31, placeOf('Forms.CheckBox.1', u32(0, data[0].length), u32(0), A5, u16(0)))},
      {props: [[260, 2]], anchor, object: object(2, 0x130, placeOf('Forms.ComboBox.1', u32(data[0].length, data[1].length), u32(0), u16(0), list), {format: 9})},
    ];
    const {workbook, parts, sheet, again, partsAgain} = await save(fileOf(shapes, {Ctls: cat(...data)}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    for (const [all, text] of [[parts, sheet], [partsAgain, partsAgain[SHEET]]]) {
      const tags = Array.from(text.matchAll(/<control [^>]*[^/]><controlPr[^>]*>/g), ([tag]) => tag);
      expect(tags).to.have.length(2);
      expect(attributesOf(find(tags[0], 'control'))).to.include({shapeId: '1025', name: 'CheckBox1'});
      expect(attributesOf(find(tags[1], 'control'))).to.include({shapeId: '1026', name: 'Control 2'});
      expect(attributesOf(find(tags[0], 'controlPr'))).to.include({linkedCell: '$A$5', defaultSize: '0'});
      expect(attributesOf(find(tags[1], 'controlPr'))).to.include({listFillRange: '$B$2:$B$4', autoPict: '0'}).and.to.not.have.property('defaultSize');
      tags.forEach((tag, i) => {
        const file = follow(all, SHEET, attributesOf(find(tag, 'control'))['r:id']);
        expect(file.type).to.match(/\/relationships\/control$/);
        const about = attributesOf(find(all[file.name], 'ax:ocx'));
        expect(about).to.include({'ax:classid': '{8BD21D40-EC42-11CE-9E0D-00AA006002F3}', 'ax:persistence': 'persistStreamInit'});
        const binary = follow(all, file.name, about['r:id']);
        expect(binary.type).to.equal('http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary');
        expect(all[binary.name].equals(data[i])).to.equal(true);
        const picture = follow(all, SHEET, attributesOf(find(tag, 'controlPr'))['r:id']);
        expect(all[picture.name].equals(png(5 + i))).to.equal(true);
      });
      const vml = all[Object.keys(all).find(name => /\.vml$/.test(name))];
      expect(vml.match(/<x:MapOCX\/>/g)).to.have.length(2);
      expect(vml).to.contain('<x:CF>Bitmap</x:CF>');
    }
  });

  it('a control keeps its license, and the cell that comes after it', async () => {
    const data = cat(Buffer.from(CHECK_BOX, 'hex'), u8(1));
    const A5 = formula(cat(u8(0x24), u16(4, 0)));
    for (const end of ['', '\0']) {
      const key = Buffer.from(`a "key" & <12-AB>${end}`, 'utf16le');
      const place = placeOf('Other.Control', u32(0, data.length), u32(key.length), key, A5, u16(0));
      const {workbook, parts, sheet, again, partsAgain} = await save(fileOf([{props, anchor, object: object(1, 0x31, place)}], {Ctls: data}));
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(warningsOf(again)).to.deep.equal([]);
      for (const all of [parts, partsAgain]) {
        const {'ax:license': license} = attributesOf(find(all['xl/activeX/activeX1.xml'], 'ax:ocx'));
        expect(license).to.equal('a &quot;key&quot; &amp; &lt;12-AB&gt;');
      }
      expect(attributesOf(find(sheet, 'controlPr')).linkedCell).to.equal('$A$5');
    }
  });

  it('an ActiveX control may have a folder', async () => {
    const shape = {props, anchor, object: object(1, 0x11, placeOf('Other.Control', u32(0x12), u32(0), u16(0), u16(0)))};
    const {workbook, parts} = await save(fileOf([shape], {MBD00000012: DOCUMENT}, {MBD00000012: CHECK_BOX}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(attributesOf(find(parts['xl/activeX/activeX1.xml'], 'ax:ocx'))).to.include({
      'ax:classid': '{8BD21D40-EC42-11CE-9E0D-00AA006002F3}',
      'ax:persistence': 'persistStorage',
    });
    expectSame(parts['xl/activeX/activeX1.bin'], flat(DOCUMENT));
  });

  it('are with the form controls, and in front of what is behind them', async () => {
    const data = cat(Buffer.from(CHECK_BOX, 'hex'), u8(1));
    const shapes = [
      {type: 1, anchor, object: X.object(2, 1)},
      {type: 201, anchor, object: X.object(7, 2), text: X.boxText('Go')},
      {props, anchor, object: object(3, 0x31, placeOf('Forms.CheckBox.1', u32(0, data.length), u32(0), u16(0, 0)))},
      {props, anchor, object: object(4, 1, placeOf('Word.Document.8', u32(1)))},
      {type: 1, anchor, object: X.object(2, 5)},
    ];
    const {workbook, parts, sheet, again} = await save(fileOf(shapes, {Ctls: data, MBD00000001: DOCUMENT}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    expect(sheet.match(/<oleObjects/g)).to.have.length(1);
    expect(sheet.match(/<controls/g)).to.have.length(1);
    expect(sheet.indexOf('<oleObjects')).to.be.below(sheet.indexOf('<controls'));
    const numbers = Array.from(parts['xl/drawings/drawing1.xml'].matchAll(/<xdr:cNvPr id="(\d+)"/g), ([, id]) => id);
    expect(numbers).to.deep.equal(['1025', '1026', '1027', '1028', '1029']);
  });

  it('come out of a group, in the same place, with a warning', async () => {
    const data = cat(Buffer.from(CHECK_BOX, 'hex'), u8(1));
    const group = {
      anchor: [2, 1, 0, 1, 0, 5, 0, 9, 0],
      object: X.object(0, 1),
      box: [0, 0, 1000, 1000],
      children: [
        {type: 1, child: [0, 0, 1000, 1000], object: X.object(2, 2)},
        {props, child: [0, 0, 500, 500], object: object(3, 0x31, placeOf('Forms.CheckBox.1', u32(0, data.length), u32(0), u16(0, 0)))},
      ],
    };
    const {workbook, parts, sheet, again} = await save(fileOf([group], {Ctls: data}));
    expect(warningsOf(workbook)).to.deep.equal([['controlParts', 1]]);
    expect(warningsOf(again)).to.deep.equal([]);
    expect(parts['xl/activeX/activeX1.bin'].equals(data)).to.equal(true);
    expect(sheet).to.match(/<from><xdr:col[^>]*>1<\/xdr:col>.*<to><xdr:col[^>]*>3<\/xdr:col>/);
  });

  it('what is not known is a warning, and the picture is there', async () => {
    const data = cat(Buffer.from(CHECK_BOX, 'hex'), u8(1));
    const unknown = formula(cat(u8(0x3a), u16(9, 4, 0)));
    const lost = {
      'a folder that is not there': placeOf('Word.Document.8', u32(9)),
      'a name without a place': placeOf('Word.Document.8'),
      'the formula of a picture of cells': formula(cat(u8(0x24), u16(4, 0))),
      'nothing at all': u8(),
    };
    for (const [name, place] of Object.entries(lost)) {
      const {workbook, sheet, again} = await save(fileOf([{props, anchor, object: object(1, 1, place)}], {MBD00000001: DOCUMENT}));
      expect(warningsOf(workbook), name).to.deep.equal([['embeddedObjects', 1]]);
      expect(sheet, name).to.not.contain('oleObject');
      expect(workbook.worksheets[0].getImages(), name).to.have.length(1);
      expect(warningsOf(again), name).to.deep.equal([]);
    }
    for (const [from, size] of [[0, 100000], [100000, 17], [0xffffffff, 0xffffffff], [0, 15]]) {
      const shape = {props, anchor, object: object(1, 0x31, placeOf('Forms.CheckBox.1', u32(from, size), u32(0), u16(0, 0)))};
      const {workbook} = await save(fileOf([shape], {Ctls: data}));
      expect(warningsOf(workbook), `${from} ${size}`).to.deep.equal([['embeddedObjects', 1]]);
    }
    const shapes = [
      {props, anchor, object: object(1, 0x31, placeOf('A.B', u32(0, 17), u32(0), unknown, u16(0)))},
      // the license is not a text
      {props, anchor, object: object(2, 0x31, placeOf('A.B', u32(0, 17), u32(4), Buffer.from('key!'), u16(0, 0)))},
      {props, anchor, object: object(3, 0x31, placeOf('A.B', u32(0, 17), u32(0xfffffff0)))},
      {props, anchor, object: object(4, 0x31, placeOf('A.B', u32(0, 17), u32(3), Buffer.from('k\0e'), u16(0, 0)))},
    ];
    const {workbook, parts} = await save(fileOf(shapes, {Ctls: data}));
    expect(warningsOf(workbook)).to.deep.equal([['controlParts', 4]]);
    expect(Object.keys(parts).filter(name => /activeX\d\.bin$/.test(name))).to.have.length(4);
    expect(parts['xl/activeX/activeX2.xml']).to.not.contain('license');
  });

  describe('a picture of cells', () => {
    const cameraOf = (id, ...tokens) => object(id, 0x81, formula(cat(...tokens)));
    const area = [u8(0x3b), u16(0, 0, 9, 0, 2)];
    const linksOf = all => Object.entries(all).filter(([name]) => /drawings\/drawing\d\.xml$/.test(name))
      .flatMap(([, text]) => Array.from(text.matchAll(/<a14:cameraTool [^>]*cellRange="([^"]*)"/g), ([, cells]) => cells));
    const read = async (shapes, change) => {
      const globals = [X.font('Arial'), X.xf(), pictures];
      const book = X.record(0x1ae, u16(2, 0x401));
      const places = X.record(0x17, u16(1, 0, 1, 1));
      const sheets = [{name: 'Sheet1', records: [X.number(0, 0, 1), X.drawing(shapes)]}, {name: 'My data', records: [X.number(0, 0, 1)]}];
      const place = cat(u8(0x3b), u16(0, 1, 4, 1, 3));
      const name = X.record(0x18, u16(0), u8(0, 4), u16(place.length, 0, 0), u8(0, 0, 0, 0, 0), Buffer.from('View'), place);
      return save(X.container({Workbook: X.stream({sheets, globals, after: [book, places, name]})}), change);
    };

    it('shows the same cells, and is an image as before', async () => {
      const shapes = [
        {props: [...props, [258, 6554]], anchor, object: cameraOf(1, u8(0x25), u16(1, 3, 1, 2))},
        {props, anchor, object: cameraOf(2, ...area)},
        {props, anchor, object: cameraOf(3, u8(0x23), u16(1, 0))},
      ];
      const {workbook, parts, again, partsAgain} = await read(shapes);
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(warningsOf(again)).to.deep.equal([]);
      const cells = ['$B$2:$C$4', "'My data'!$A$1:$C$10", 'View'].map(text => text.replace(/'/g, '&apos;'));
      expect(linksOf(parts)).to.deep.equal(cells);
      expect(linksOf(partsAgain)).to.deep.equal(cells);
      expect(workbook.worksheets[0].getImages()).to.have.length(3);
      expect(again.worksheets[0].getImages()).to.have.length(3);
      expect(parts['xl/drawings/drawing1.xml']).to.contain('<a:srcRect l="10001"/>');
    });

    it('follows its cells and the name of their sheet', async () => {
      const shapes = [{props, anchor, object: cameraOf(1, u8(0x25), u16(1, 3, 1, 2))}, {props, anchor, object: cameraOf(2, ...area)}];
      const cellsOf = async change => {
        const {parts, partsAgain} = await read(shapes, change);
        expect(linksOf(partsAgain)).to.deep.equal(linksOf(parts));
        return linksOf(parts).map(text => text.replace(/&apos;/g, "'"));
      };
      const moved = await cellsOf(({worksheets: [sheet]}) => sheet.spliceRows(1, 0, [], []));
      expect(moved).to.deep.equal(['$B$4:$C$6', "'My data'!$A$1:$C$10"]);
      const renamed = await cellsOf(({worksheets: [, sheet]}) => {
        sheet.name = 'Other';
      });
      expect(renamed).to.deep.equal(['$B$2:$C$4', "'Other'!$A$1:$C$10"]);
      const removed = await cellsOf(workbook => workbook.removeWorksheet(2));
      expect(removed).to.deep.equal(['$B$2:$C$4', '#REF!']);
    });

    it('stays in its group', async () => {
      const group = {
        anchor: [2, 1, 0, 1, 0, 5, 0, 9, 0],
        object: X.object(0, 1),
        box: [0, 0, 1000, 1000],
        children: [
          {type: 1, child: [0, 0, 1000, 1000], object: X.object(2, 2)},
          {type: 75, props, child: [0, 0, 500, 500], object: cameraOf(3, u8(0x24), u16(4, 0))},
        ],
      };
      const {workbook, parts, partsAgain} = await read([group]);
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(linksOf(parts)).to.deep.equal(['$A$5']);
      expect(linksOf(partsAgain)).to.deep.equal(['$A$5']);
      expect(parts['xl/drawings/drawing1.xml']).to.match(/<xdr:grpSp>.*cameraTool.*<\/xdr:grpSp>/);
    });

    it('is only a picture if the cells are not known, with a warning', async () => {
      const shapes = [[u8(0x3a), u16(9, 4, 0)], [], [u8(0x24, 1)], [u8(0x24), u16(4, 0), u8(0x12)]].map((tokens, i) => ({props, anchor, object: cameraOf(i + 1, ...tokens)}));
      const {workbook, parts, again} = await read(shapes);
      expect(warningsOf(workbook)).to.deep.equal([['embeddedObjects', 4]]);
      expect(warningsOf(again)).to.deep.equal([]);
      expect(linksOf(parts)).to.deep.equal([]);
      expect(workbook.worksheets[0].getImages()).to.have.length(4);
    });
  });

  describe('a document that is in another file', () => {
    const book = place => X.record(0x1ae, u16(0), X.text16(place));
    const item = (name, flags) => X.record(0x23, u16(flags), u32(7), X.text8(name));
    const refs = X.record(0x17, u16(2, 0, 0xfffe, 0xfffe, 1, 0xfffe, 0xfffe));
    const links = [
      book('Word.Document.8\x03C:\\my docs\\a.doc'),
      item('!OLE_LINK1', 0x12),
      item('\'', 0x12),
      item('\'', 0x8010),
      book('Other.App\x03b.dat'),
      item('\'', 0x12),
      refs,
    ];
    const nameOf = (ref, number, token = 0x39) => formula(cat(u8(token), u16(ref), u32(number)));
    const linkOf = (id, place, flags = 3, more = {}) => ({props, anchor, object: object(id, flags, place, more)});
    const tagsOf = text => Array.from(text.matchAll(/<mc:Choice[^>]*><oleObject [^>]*><objectPr[^>]*>/g), ([tag]) => tag);
    const externalOf = parts => Object.keys(parts).filter(name => /externalLinks\/externalLink/.test(name));

    it('says which one it is and when to update it, with its picture and its place', async () => {
      const shapes = [
        linkOf(1, nameOf(0, 2)),
        // the name has only two of its four bytes
        linkOf(2, nameOf(0, 0x70003, 0x59), 0x20b, {format: 9}),
        linkOf(3, nameOf(1, 1, 0x79)),
      ];
      const {workbook, parts, sheet, again, partsAgain} = await save(fileOf(shapes, {}, {}, links));
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(warningsOf(again)).to.deep.equal([]);
      expect(workbook.worksheets[0].getImages()).to.have.length(0);
      for (const [all, text] of [[parts, sheet], [partsAgain, partsAgain[SHEET]]]) {
        const tags = tagsOf(text);
        expect(tags.map(tag => attributesOf(find(tag, 'oleObject')))).to.deep.equal([
          {progId: 'Word.Document.8', link: '[1]!&apos;&apos;&apos;&apos;', oleUpdate: 'OLEUPDATE_ALWAYS', shapeId: '1025'},
          {progId: 'Word.Document.8', dvAspect: 'DVASPECT_ICON', link: '[1]!&apos;&apos;&apos;&apos;', oleUpdate: 'OLEUPDATE_ONCALL', autoLoad: '1', shapeId: '1026'},
          {progId: 'Other.App', link: '[2]!&apos;&apos;&apos;&apos;', oleUpdate: 'OLEUPDATE_ALWAYS', shapeId: '1027'},
        ]);
        tags.forEach(tag => {
          const {'r:id': picture, ...about} = attributesOf(find(tag, 'objectPr'));
          expect(about).to.deep.equal({defaultSize: '0', dde: '1'});
          expect(all[follow(all, SHEET, picture).name].equals(png())).to.equal(true);
        });
        expect(text).to.contain('<mc:Fallback><oleObject progId="Other.App" link="[2]!&apos;&apos;&apos;&apos;" oleUpdate="OLEUPDATE_ALWAYS" shapeId="1027"/></mc:Fallback>');
        const vml = all[Object.keys(all).find(name => /\.vml$/.test(name))];
        expect(vml.match(/<x:DDE\/>/g)).to.have.length(3);
        expect(vml).to.contain('<x:CF>Pict</x:CF><x:AutoPict/><x:DDE/></x:ClientData>');
        expect(all['xl/drawings/drawing1.xml']).to.contain('<a14:compatExt spid="_x0000_s1026"/>');
        // nothing is in this file
        expect(Object.keys(all).filter(name => /embeddings/.test(name))).to.deep.equal([]);
        expect(all[`${SHEET.replace('sheet1', '_rels/sheet1')}.rels`]).to.not.contain('/oleObject"');
        // the number is the place of the file in the workbook
        const ids = Array.from(all['xl/workbook.xml'].matchAll(/<externalReference r:id="([^"]*)"/g), ([, id]) => id);
        const [first, second] = ids.map(id => all[follow(all, 'xl/workbook.xml', id).name]);
        expect(first).to.contain('progId="Word.Document.8"').and.to.contain('<oleItem name="&apos;" advise="1"/><oleItem name="&apos;" icon="1"/>');
        expect(second).to.contain('progId="Other.App"');
      }
    });

    it('stays when the rows move and a sheet has a new name, and goes away with its sheet', async () => {
      const bytes = fileOf([linkOf(1, nameOf(0, 2))], {}, {}, links);
      const {sheet, partsAgain} = await save(bytes, ({worksheets: [first]}) => {
        first.spliceRows(1, 0, [], []);
        first.name = 'Other';
      });
      for (const text of [sheet, partsAgain[SHEET]]) {
        const [tag] = tagsOf(text);
        expect(attributesOf(find(tag, 'oleObject')).link).to.equal('[1]!&apos;&apos;&apos;&apos;');
      }
      const {parts} = await save(bytes, workbook => {
        workbook.addWorksheet('Other');
        workbook.removeWorksheet(1);
      });
      expect(Object.values(parts).filter(text => typeof text === 'string' && text.includes('<oleObject'))).to.have.length(0);
    });

    it('comes out of a group, with a warning', async () => {
      const group = {
        anchor: [2, 1, 0, 1, 0, 5, 0, 9, 0],
        object: X.object(0, 1),
        box: [0, 0, 1000, 1000],
        children: [
          {type: 1, child: [0, 0, 1000, 1000], object: X.object(2, 2)},
          {props, child: [0, 0, 500, 500], object: object(3, 3, nameOf(0, 2))},
        ],
      };
      const {workbook, sheet, again} = await save(fileOf([group], {}, {}, links));
      expect(warningsOf(workbook)).to.deep.equal([['controlParts', 1]]);
      expect(warningsOf(again)).to.deep.equal([]);
      expect(tagsOf(sheet)).to.have.length(1);
    });

    it('is only a picture if the link is not known, with a warning', async () => {
      const program = [X.record(0x1ae, u16(0), X.text16('App\x03Topic')), item('\'', 2), refs];
      const wrong = {
        'a part of a document': [nameOf(0, 1), links],
        'a name that is not there': [nameOf(0, 9), links],
        'the name zero': [nameOf(0, 0), links],
        'no files': [nameOf(0, 1), []],
        'a cell': [formula(cat(u8(0x24), u16(4, 0))), links],
        'two names': [formula(cat(u8(0x39), u16(0), u32(1), u8(0x39), u16(0), u32(1), u8(3))), links],
        'the data of a program': [nameOf(0, 1), program],
      };
      for (const [name, [place, globals]] of Object.entries(wrong)) {
        const {workbook, sheet, again, parts} = await save(fileOf([linkOf(1, place)], {}, {}, globals));
        expect(warningsOf(workbook), name).to.deep.include(['embeddedObjects', 1]);
        expect(sheet, name).to.not.contain('oleObject');
        expect(workbook.worksheets[0].getImages(), name).to.have.length(1);
        expect(warningsOf(again), name).to.deep.equal([]);
        // the file that it does not know stays
        expect(externalOf(parts), name).to.have.length({[links.length]: 2, [program.length]: 1, 0: 0}[globals.length]);
      }
      // a control has its data here
      const {workbook} = await save(fileOf([linkOf(1, nameOf(0, 2), 0x13)], {}, {}, links));
      expect(warningsOf(workbook)).to.deep.include(['embeddedObjects', 1]);
    });

    it('a record that is cut anywhere does not stop the file', async () => {
      const place = nameOf(0, 2);
      for (let size = 0; size < place.length; size++) {
        const {again} = await save(fileOf([linkOf(1, place.subarray(0, size))], {}, {}, links));
        expect(warningsOf(again), `${size} bytes`).to.deep.equal([]);
      }
    });
  });

  it('without a picture it is there too', async () => {
    const shape = {props: [], anchor, object: object(1, 1, placeOf('Word.Document.8', u32(1)))};
    const {workbook, parts, sheet, again} = await save(fileOf([shape], {MBD00000001: DOCUMENT}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(warningsOf(again)).to.deep.equal([]);
    expect(attributesOf(find(sheet, 'objectPr'))).to.not.have.property('r:id');
    expectSame(parts['xl/embeddings/oleObject1.bin'], flat(DOCUMENT));
  });

  it('the same document many times does not take all the memory', async () => {
    const big = {Contents: Buffer.alloc(1048576, 1)};
    const shapes = Array.from({length: 3000}, (_, i) => ({props, anchor, object: object(i + 1, 1, placeOf('A.B', u32(1)))}));
    let message;
    try {
      await load(fileOf(shapes, {MBD00000001: big}));
    } catch (error) {
      ({message} = error);
    }
    expect(message).to.match(/OXCEL_MAX_UNPACKED_MB/);
  });

  it('a folder that is not whole is looked at once, for all the objects that have it', async () => {
    let folder = {Contents: u8(1)};
    for (let i = 0; i < 40; i++) folder = {inside: folder};
    for (let i = 0; i < 3000; i++) folder[`p${i}`] = u8();
    const count = 5000;
    const shapes = Array.from({length: count}, (_, i) => ({props, anchor, object: object(i + 1, 1, placeOf('', u32(i % 2)))}));
    // each time it would take 3 MB of the limit
    const workbook = await load(fileOf(shapes, {MBD00000001: folder}));
    expect(warningsOf(workbook)).to.deep.equal([['embeddedObjects', count]]);
  });

  it('a document that is cut is a warning, and not a document with less in it', async () => {
    const bytes = fileOf([{props, anchor, object: object(1, 1, placeOf('Word.Document.8', u32(1)))}], {MBD00000001: DOCUMENT});
    const entry = bytes.lastIndexOf(cat(Buffer.from('WordDocument', 'utf16le'), u16(0)));
    expect(bytes.readUInt32LE(entry + 120)).to.equal(5000);
    bytes.writeUInt32LE(9000, entry + 120);
    const {workbook, sheet} = await save(bytes);
    expect(warningsOf(workbook)).to.deep.equal([['embeddedObjects', 1]]);
    expect(sheet).to.not.contain('oleObject');
  });

  it('a record that is cut anywhere does not stop the file', async () => {
    const data = cat(Buffer.from(CHECK_BOX, 'hex'), u8(1));
    const A5 = formula(cat(u8(0x24), u16(4, 0)));
    const place = placeOf('Forms.CheckBox.1', u32(0, 17), u32(4), Buffer.from('key!'), A5, A5);
    for (let size = 0; size < place.length; size++) {
      const shape = {props, anchor, object: object(1, 0x31, place.subarray(0, size))};
      const {again} = await save(fileOf([shape], {Ctls: data}));
      expect(warningsOf(again), `${size} bytes`).to.deep.equal([]);
    }
  });

  it('stay when the rows move, and go away with their sheet and with ignoreNodes', async () => {
    const bytes = fs.readFileSync(path.join(DATA, 'embedded.xls'));
    const workbook = await load(bytes);
    const [sheet] = workbook.worksheets;
    const embeddings = async file => Object.keys(await partsOf(await file.xlsx.writeBuffer())).filter(name => /embeddings\/./.test(name));
    const before = find((await partsOf(await workbook.xlsx.writeBuffer()))[SHEET], 'oleObject');
    sheet.spliceRows(1, 0, [], []);
    const after = await partsOf(await workbook.xlsx.writeBuffer());
    expect(find(after[SHEET], 'oleObject')).to.equal(before);
    expect(await embeddings(workbook)).to.have.length(1);
    workbook.addWorksheet('Other');
    workbook.removeWorksheet(sheet.id);
    expect(await embeddings(workbook)).to.deep.equal([]);
    const without = new ExcelJS.Workbook();
    await without.xlsx.load(bytes, {ignoreNodes: ['drawing']});
    expect(await embeddings(without)).to.deep.equal([]);
  });

  it('the cells of a control move with the rows, and their sheet may have a new name', async () => {
    const data = cat(Buffer.from(CHECK_BOX, 'hex'), u8(1));
    const A5 = formula(cat(u8(0x24), u16(4, 0)));
    const list = formula(cat(u8(0x25), u16(1, 3, 1, 1)));
    const shape = {props, anchor, object: object(1, 0x31, placeOf('A.B', u32(0, 17), u32(0), A5, list))};
    const {sheet, partsAgain} = await save(fileOf([shape], {Ctls: data}), ({worksheets: [first]}) => first.spliceRows(1, 0, [], []));
    for (const text of [sheet, partsAgain[SHEET]]) {
      expect(attributesOf(find(text, 'controlPr'))).to.include({linkedCell: '$A$7', listFillRange: '$B$4:$B$6'});
    }
  });

  it('are in an .xlsm with the macros', async () => {
    const data = cat(Buffer.from(CHECK_BOX, 'hex'), u8(1));
    const shape = {props, anchor, object: object(1, 0x31, placeOf('Forms.CheckBox.1', u32(0, 17), u32(0), u16(0, 0)))};
    const macros = {VBA: {dir: Buffer.from('dir'), _VBA_PROJECT: Buffer.from('project')}, PROJECT: Buffer.from('ID')};
    const workbook = await load(fileOf([shape], {Ctls: data, _VBA_PROJECT_CUR: macros}));
    const parts = await partsOf(await workbook.xlsx.writeBuffer({macros: true}));
    expect(warningsOf(workbook)).to.deep.equal([]);
    expect(parts).to.include.keys('xl/vbaProject.bin', 'xl/activeX/activeX1.bin');
    expect(parts['[Content_Types].xml']).to.contain('macroEnabled');
  });
});
