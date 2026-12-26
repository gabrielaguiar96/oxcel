// Excel 2007 and later write each shape of an .xls twice: with the old properties, and in a small
// package as an .xlsx has it. The packages here are like those of Excel, made by hand.
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, cat, record} = X;
const MAIN = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const SHEET = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TYPES = 'http://schemas.microsoft.com/office/2006/relationships';
const PACKAGE = 937;

const anchor = [2, 1, 512, 2, 128, 3, 0, 6, 0];
const wide = text => Buffer.from(`${text}\0`, 'utf16le');
const png = (...more) => Buffer.from([0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10, ...more]);

const relsOf = list =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list
    .map(([id, type, target, mode]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`)
    .join('')}</Relationships>`;

// `rels` are those of the shape: [id, type, target, mode]
const pack = async (xml, {type = 'shapeXml', rels, files = {}, root} = {}) => {
  const zip = new JSZip();
  const name = type.toLowerCase();
  zip.file('[Content_Types].xml', '<Types/>');
  zip.file('_rels/.rels', root || relsOf([['rId2', `${TYPES}/downRev`, 'drs/downrev.xml'], ['rId1', `${TYPES}/${type}`, `drs/${name}.xml`]]));
  zip.file(`drs/${name}.xml`, xml);
  if (rels) zip.file(`drs/_rels/${name}.xml.rels`, relsOf(rels));
  Object.entries(files).forEach(([file, data]) => zip.file(file, data));
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

const inAnchor = shape =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:anchor xmlns:xdr="${SHEET}"><xdr:twoCellAnchor>` +
  '<xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
  '<xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  `${shape}<xdr:clientData/></xdr:twoCellAnchor></xdr:anchor>`;
const inGroup = shape => `<xdr:object xmlns:xdr="${SHEET}">${shape}</xdr:object>`;

const STYLE =
  '<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef>' +
  '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>' +
  '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>';
const FRAME = '<a:off x="5" y="6"/><a:ext cx="7" cy="8"/>';
const GLOW = '<a:effectLst><a:glow rad="63500"><a:schemeClr val="accent2"><a:alpha val="40000"/></a:schemeClr></a:glow></a:effectLst>';
const bodyOf = (text, more = '') => `<xdr:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr sz="1100">${more}</a:rPr><a:t>${text}</a:t></a:r></a:p></xdr:txBody>`;
const spOf = ({turn = '', form = '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>', looks = '', style = '', body = '', about = '', is = ''} = {}) =>
  `<xdr:sp macro="other" textlink="B9" xmlns:a="${MAIN}" xmlns:r="${OFFICE}"><xdr:nvSpPr><xdr:cNvPr id="77" name="Inside">${about}</xdr:cNvPr><xdr:cNvSpPr${is}/></xdr:nvSpPr>` +
  `<xdr:spPr><a:xfrm${turn}>${FRAME}</a:xfrm>${form}${looks}</xdr:spPr>${style}${body}</xdr:sp>`;

const box = (props, more = {}) => ({type: 1, anchor, props: [[896, wide('It')], ...props], object: X.object(2, 1), ...more});

const save = async (shapes, {rules, ...more} = {}) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(X.file([X.drawing(shapes, rules)], more));
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const textOf = name => (zip.files[name] ? zip.files[name].async('string') : '');
  return {
    zip,
    workbook,
    xml: await textOf('xl/drawings/drawing1.xml'),
    rels: await textOf('xl/drawings/_rels/drawing1.xml.rels'),
    warnings: workbook.warnings.map(({feature, count}) => [feature, count]),
  };
};
// only one shape, with this package
const saveOne = async (xml, how, {props = [], ...more} = {}) =>
  save([box([...props, [PACKAGE, await pack(xml, how)]], more)], more);

(engine && engine.name === 'rust' ? describe : describe.skip)('the shapes of Excel 2007 in an .xls', () => {
  it('look as there, and are where the old records say', async () => {
    const xml = inAnchor(spOf({turn: ' rot="1620000" flipH="1"', looks: `<a:solidFill><a:schemeClr val="accent6"/></a:solidFill>${GLOW}`, style: STYLE}));
    // an .xls turns it first, and then it changes its sides
    const {xml: saved, warnings} = await saveOne(xml, {}, {props: [[4, 333 * 65536]], flags: 0xa40});
    expect(warnings).to.deep.equal([]);
    expect(saved).to.include('prst="roundRect"');
    expect(saved).to.include('<a:solidFill><a:schemeClr val="accent6"/></a:solidFill><a:effectLst><a:glow rad="63500">');
    expect(saved).to.include(STYLE);
    expect(saved).to.include('<a:xfrm rot="1620000" flipH="1"><a:off x="914400" y="404813"/>');
    // the number, the name, the macro and the cell are not those of the package
    expect(saved).to.match(/<xdr:cNvPr id="1025" name="It"\/>/);
    expect(saved).to.include('<xdr:sp macro="" textlink="">');
    expect(saved).to.include('<xdr:from><xdr:col>1</xdr:col>');
    expect(saved).not.to.match(/Inside|xmlns:a="[^"]*" [^>]*rot/);
  });

  it('have their text, with links in it', async () => {
    const body = bodyOf('Tom &amp; co', '<a:hlinkClick r:id="rId7" tooltip="Go"/>');
    const rels = [['rId7', `${OFFICE}/hyperlink`, 'https://example.com/?a=1&amp;b=2', 'External']];
    const {xml, rels: saved, warnings} = await saveOne(inAnchor(spOf({body, is: ' txBox="1"'})), {rels}, {text: X.boxText('Tom & co')});
    expect(warnings).to.deep.equal([]);
    expect(xml).to.include('<a:t>Tom &amp; co</a:t>');
    expect(xml).to.include('<xdr:cNvSpPr txBox="1"/>');
    const [, id] = /<a:hlinkClick [^>]*r:id="(\w+)"[^>]*tooltip="Go"\/>/.exec(xml);
    expect(saved).to.match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*Target="https://example.com/\\?a=1&amp;b=2" TargetMode="External"/>`));
  });

  it('that are WordArt have the form of their words', async () => {
    const body = '<xdr:txBody><a:bodyPr><a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp></a:bodyPr><a:p><a:r><a:t>Big</a:t></a:r></a:p></xdr:txBody>';
    const words = {type: 156, anchor, props: [[192, wide('Big')], [PACKAGE, await pack(inAnchor(spOf({body})))]], object: X.object(30, 1), text: X.boxText('Big')};
    const {xml, warnings} = await save([words]);
    expect(warnings).to.deep.equal([]);
    expect(xml).to.include('<a:prstTxWarp prst="textWave1">');
    words.props[1][1] = Buffer.from('damaged');
    const other = await save([words]);
    expect(other.warnings).to.deep.equal([['shapeParts', 1]]);
    // the old records have the words and their form too
    expect(other.xml).to.match(/<a:prstTxWarp prst="textWave1"><a:avLst><a:gd [^]*<a:t>Big</);
  });

  it('that are lines hold on to the shapes of the old records', async () => {
    const line =
      `<xdr:cxnSp macro="" xmlns:a="${MAIN}"><xdr:nvCxnSpPr><xdr:cNvPr id="32" name="X"/><xdr:cNvCxnSpPr><a:stCxn id="55" idx="6"/><a:endCxn id="1041" idx="0"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr>` +
      `<xdr:spPr><a:xfrm rot="16200000" flipH="1">${FRAME}</a:xfrm><a:prstGeom prst="bentConnector3"><a:avLst><a:gd name="adj1" fmla="val -213"/></a:avLst></a:prstGeom></xdr:spPr></xdr:cxnSp>`;
    // the user drew this one, so the old records do not say what its points are
    const drawn = box([[322, 9], [323, 9], [325, X.list(4, 0, 0x90009, 9)]], {type: 0, object: X.object(9, 1)});
    const shapes = [
      drawn,
      box([], {object: X.object(2, 2)}),
      {type: 34, flags: 0xa40, anchor, props: [[4, 90 * 65536], [PACKAGE, await pack(inAnchor(line), {type: 'connectorXml'})]], object: X.object(1, 3)},
    ];
    const {xml, warnings} = await save(shapes, {rules: [{line: 1027, from: [1025, 2], to: [1026, 3]}]});
    expect(warnings).to.deep.equal([]);
    expect(xml).to.include('<xdr:cNvCxnSpPr><a:stCxn id="1025" idx="6"/><a:endCxn id="1026" idx="0"/></xdr:cNvCxnSpPr>');
    expect(xml).to.include('fmla="val -213"');
    // on its side, so it is as wide as the place is high
    expect(xml).to.match(/<a:xfrm rot="16200000" flipH="1"><a:off x="\d+" y="\d+"\/><a:ext cx="566737" cy="914400"\/>/);
  });

  it('that are in a group have their place in it', async () => {
    const member = async (id, child) => ({
      type: 1,
      child,
      flags: 0xa02,
      props: [[PACKAGE, await pack(inGroup(spOf({looks: GLOW})))]],
      object: X.object(2, id),
    });
    const children = [await member(2, [0, 0, 50, 100]), await member(3, [50, 0, 100, 100])];
    const {xml, warnings} = await save([{children, box: [0, 0, 100, 100], anchor, object: X.object(0, 1)}]);
    expect(warnings).to.deep.equal([]);
    expect(xml.match(/<a:glow /g)).to.have.length(2);
    const places = xml.match(/<a:off x="\d+"/g).map(text => Number(text.slice(10, -1)));
    expect(places).to.deep.equal([914400, 914400, 914400 + 457200]);
  });

  it('that are a picture have its shadow, and the picture is there once', async () => {
    const picture = `<xdr:pic xmlns:a="${MAIN}" xmlns:r="${OFFICE}"><xdr:nvPicPr><xdr:cNvPr id="2" name="P" title="Seen"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:srcRect l="1000"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr bwMode="auto"><a:xfrm>${FRAME}</a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:effectLst><a:outerShdw blurRad="63500"><a:prstClr val="black"/></a:outerShdw></a:effectLst></xdr:spPr></xdr:pic>`;
    const rels = [['rId1', `${OFFICE}/image`, 'media/image1.png']];
    const given = await pack(inAnchor(picture), {type: 'pictureXml', rels, files: {'drs/media/image1.png': png(1)}});
    const globals = [X.font('Arial'), X.xf(), X.pictures([{kind: 0xf01e, instance: 0x6e0, data: cat(Buffer.alloc(17), png(1))}])];
    const {xml, rels: saved, warnings, zip, workbook} = await save(
      [{type: 75, anchor, props: [[260, 1], [PACKAGE, given]], object: X.object(8, 1)}],
      {globals}
    );
    expect(warnings).to.deep.equal([]);
    expect(xml).to.include('<a:outerShdw blurRad="63500">');
    expect(xml).to.include('prst="ellipse"');
    expect(xml).to.include('title="Seen"');
    expect(saved).to.include('image1.png');
    expect(Object.keys(zip.files).filter(name => /media\/./.test(name))).to.have.length(1);
    expect(workbook.worksheets[0].getImages()).to.have.length(1);
  });

  it('that are full of a picture bring it', async () => {
    const looks = '<a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>';
    const rels = [['rId1', `${OFFICE}/image`, '../drs/media/a.png']];
    const {xml, zip, warnings} = await saveOne(inAnchor(spOf({looks})), {rels, files: {'drs/media/a.png': png(2, 3)}});
    expect(warnings).to.deep.equal([]);
    expect(xml).to.match(/<a:blipFill><a:blip xmlns:r="[^"]*" r:embed="rId1"\/>/);
    expect(await zip.files['xl/media/image1.png'].async('nodebuffer')).to.deep.equal(png(2, 3));
  });

  it('have what is known of newer versions, and a warning for the rest', async () => {
    const known = `<a:extLst><a:ext uri="{1}"><a14:hiddenFill xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a:noFill/></a14:hiddenFill></a:ext></a:extLst>`;
    const one = await saveOne(inAnchor(spOf({looks: known})));
    expect(one.warnings).to.deep.equal([]);
    expect(one.xml).to.include('<a14:hiddenFill xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a:noFill/></a14:hiddenFill>');
    const layer =
      '<a:blipFill><a:blip r:embed="rId1"><a:extLst><a:ext uri="{2}"><a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
      '<a14:imgLayer r:embed="rId2"><a14:imgEffect/></a14:imgLayer></a14:imgProps></a:ext></a:extLst></a:blip></a:blipFill>';
    const rels = [
      ['rId1', `${OFFICE}/image`, 'media/image1.png'],
      ['rId2', 'http://schemas.microsoft.com/office/2007/relationships/hdphoto', 'media/hdphoto1.wdp'],
    ];
    const files = {'drs/media/image1.png': png(1), 'drs/media/hdphoto1.wdp': u8(0x49, 0x49, 0xbc)};
    const photo = await saveOne(inAnchor(spOf({looks: layer})), {rels, files});
    expect(photo.warnings).to.deep.equal([]);
    expect(photo.xml).to.match(/<a14:imgLayer [^>]*r:embed="rId2"/);
    expect(photo.rels).to.match(/relationships\/hdphoto" Target="[^"]*\.wdp"/);
    expect(await photo.zip.files['[Content_Types].xml'].async('string')).to.include('image/vnd.ms-photo');
    const other = await saveOne(inAnchor(spOf({looks: `<a:solidFill/>${known.replace('office/drawing/2010/main', 'office/new')}`})));
    expect(other.warnings).to.deep.equal([['shapeParts', 1]]);
    expect(other.xml).to.include('prst="roundRect"');
    expect(other.xml).not.to.include('hiddenFill');
  });

  describe('with a package that is not good are as the old properties say', () => {
    // a rectangle, and not the one with round corners
    const isOld = ({xml, warnings}) => {
      expect(warnings).to.deep.equal([['shapeParts', 1]]);
      expect(xml).to.include('prst="rect"');
      expect(xml).not.to.include('roundRect');
    };
    const good = spOf();

    it('if an older program changed the text or the color', async () => {
      isOld(await saveOne(inAnchor(spOf({body: bodyOf('Before')})), {}, {text: X.boxText('After')}));
      isOld(await saveOne(inAnchor(good), {}, {text: X.boxText('After')}));
      const looks = '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>';
      isOld(await saveOne(inAnchor(spOf({looks})), {}, {props: [[385, 255]]}));
      isOld(await saveOne(inAnchor(spOf({looks: `<a:ln>${looks}</a:ln>`})), {}, {props: [[448, 255]]}));
      isOld(await saveOne(inAnchor(good), {}, {props: [[4, 65536]]}));
      isOld(await saveOne(inAnchor(good), {}, {props: [[703, 0x80008]], flags: 0xa80}));
      const same = await saveOne(inAnchor(spOf({looks})), {}, {props: [[385, 0xff00]]});
      expect(same.warnings).to.deep.equal([]);
    });

    it('if the theme of its colors is not read', async () => {
      const globals = [X.font('Arial'), X.xf(), record(0x896, Buffer.alloc(16), Buffer.from('not a theme'))];
      const xml = inAnchor(spOf({style: STYLE}));
      const {warnings, xml: saved} = await saveOne(xml, {}, {globals});
      expect(warnings).to.deep.include(['shapeParts', 1]);
      expect(saved).to.include('prst="rect"');
      const plain = await saveOne(inAnchor(good), {}, {globals});
      expect(plain.xml).to.include('roundRect');
    });

    it('if the package is cut, or is of something else', async () => {
      const bytes = await pack(inAnchor(good));
      const cuts = [Buffer.alloc(0), u8(1, 2, 3), bytes.subarray(0, bytes.length - 30), bytes.subarray(40)];
      const broken = Buffer.from(bytes);
      broken.fill(255, 60, bytes.length - 700);
      const others = [
        await pack(inAnchor(good), {root: '<Relationships/>'}),
        await pack(inAnchor(good), {root: relsOf([['a', `${TYPES}/shapeXml`, 'gone.xml']])}),
        await pack(inAnchor(good), {type: 'connectorXml'}),
        await pack(inAnchor(good), {type: 'groupShapeXml'}),
      ];
      for (const one of [...cuts, broken, ...others]) {
        // eslint-disable-next-line no-await-in-loop
        isOld(await save([box([[PACKAGE, one]])]));
      }
      // one letter is another one, and the XML is still good
      const zip = await JSZip.loadAsync(bytes);
      const plain = await zip.generateAsync({type: 'nodebuffer', compression: 'STORE'});
      plain[plain.indexOf('roundRect') + 5] = 0x72;
      isOld(await save([box([[PACKAGE, plain]])]));
      // what comes after the end does not matter
      expect((await save([box([[PACKAGE, cat(bytes, Buffer.alloc(9))]])])).warnings).to.deep.equal([]);
    });

    it('if the XML has what is not known', async () => {
      const deep = `${'<a:x>'.repeat(100)}${'</a:x>'.repeat(100)}`;
      const list = [
        '',
        'text',
        inAnchor(good).replace('</xdr:sp>', ''),
        `<!DOCTYPE x [<!ENTITY e "x">]>${inAnchor(good).replace(/^.*\n/, '')}`,
        inAnchor(good + good),
        inAnchor(`<xdr:grpSp>${good}</xdr:grpSp>`),
        inAnchor(spOf({looks: deep})),
        inAnchor(spOf({form: ''})),
        inAnchor(spOf({looks: '<a:ln/><a:noFill/>'})),
        inAnchor(spOf({looks: '<a:ln><x:y xmlns:x="other"/></a:ln>'})),
        inAnchor(spOf({looks: '<a:ln><xdr:sp/></a:ln>'})),
        inAnchor(spOf({looks: '<a:ln r:id="rId1"/>'})),
        inAnchor(spOf({looks: '<a:ln>words<a:noFill/></a:ln>'})),
        inAnchor(spOf({looks: '<a:blipFill><a:blip r:embed="rId9"/></a:blipFill>'})),
        inAnchor(spOf({looks: '<a:blipFill><a:blip r:link="rId1"/></a:blipFill>'})),
        inAnchor(spOf({turn: ' rot="x"'})),
      ];
      const rels = [['rId1', `${OFFICE}/image`, 'https://example.com/a.png', 'External'], ['rId2', `${OFFICE}/oleObject`, 'a.bin']];
      for (const xml of list) {
        // eslint-disable-next-line no-await-in-loop
        isOld(await saveOne(xml, {rels}));
      }
    });

    it('if it is very big, or there is no room for all', async () => {
      isOld(await saveOne(inAnchor(good) + ' '.repeat(2 << 20)));
      const before = process.env.OXCEL_MAX_UNPACKED_MB;
      process.env.OXCEL_MAX_UNPACKED_MB = 16;
      try {
        const many = async (xml, how) => {
          const bytes = await pack(xml, how);
          const shapes = Array.from({length: 20}, (_, i) => box([[PACKAGE, bytes]], {object: X.object(2, i + 1)}));
          return save(shapes).then(() => 'none', ({message}) => message);
        };
        const LIMIT = /OXCEL_MAX_UNPACKED_MB changes the limit/;
        expect(await many(inAnchor(spOf({looks: `<a:ln>${'<a:x/>'.repeat(2000)}</a:ln>`})))).to.match(LIMIT);
        const rels = [['rId1', `${OFFICE}/image`, 'media/a.png']];
        expect(await many(inAnchor(good), {rels, files: {'drs/media/a.png': Buffer.alloc(2 << 20)}})).to.match(LIMIT);
        expect(await many(inAnchor(good))).to.equal('none');
      } finally {
        if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
        else process.env.OXCEL_MAX_UNPACKED_MB = before;
      }
    });
  });
});
