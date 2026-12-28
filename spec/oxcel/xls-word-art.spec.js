// The WordArt of an .xls, and that it is in the .xlsx that comes out.
//
// LibreOffice made word-art.xls from word-art.xlsx, which has each form twice: as usual, and with its
// handles in another place. What it does not write is here as records.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const DATA = path.join(__dirname, 'data/xls');
const ONE = 65536;
const TEXT = 255;
const [STRIKE, SMALL, UNDERLINE, ITALIC, BOLD, SAME_HEIGHT, KERN, VERTICAL, WORDS, REVERSE] = [0, 1, 3, 4, 5, 7, 12, 13, 14, 15];

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const read = name => fs.readFileSync(path.join(DATA, name));
const xmlOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.files['xl/drawings/drawing1.xml'];
  return part ? part.async('string') : '';
};
const save = async (shapes, more) => {
  const workbook = await load(X.file([X.drawing(shapes)], more));
  const saved = await workbook.xlsx.writeBuffer();
  return {saved, xml: await xmlOf(saved), warnings: workbook.warnings.map(({feature, count}) => [feature, count])};
};

const anchor = [2, 1, 512, 2, 128, 3, 0, 6, 0];
const wide = text => Buffer.from(`${text}\0`, 'utf16le');
const flags = (...bits) => [TEXT, bits.reduce((all, bit) => all + (ONE + 1) * 2 ** bit, 0)];
const art = (type, props = [], more = {}) => ({type, anchor, props: [[192, wide('Big')], ...props], object: X.object(30, 1), ...more});

const attribute = (xml, tag, name) => {
  const [text = ''] = new RegExp(`<${tag}[ />][^>]*`).exec(xml) || [];
  return (new RegExp(` ${name}="([^"]*)"`).exec(text) || [])[1];
};
const wordsOf = xml => (xml.match(/<a:t>[^<]*/g) || []).map(text => text.slice(5));
const warpOf = xml => [attribute(xml, 'a:prstTxWarp', 'prst'), [...xml.matchAll(/<a:gd name="adj\d?" fmla="val (-?\d+)"/g)].map(([, value]) => Number(value))];
// by the name of the shape
const allOf = xml => {
  const all = new Map();
  xml.split('<xdr:twoCellAnchor').slice(1).forEach(one => all.set(attribute(one, 'xdr:cNvPr', 'name'), one));
  return all;
};

// what each form has if the .xls does not say it, from the number 136 on
const USUAL = [
  ['textPlain', 50000],
  ['textStop', 22222],
  ['textTriangle', 50000],
  ['textTriangleInverted', 50000],
  ['textChevron', 25000],
  ['textChevronInverted', 75000],
  ['textRingInside', 62500],
  ['textRingOutside', 62500],
  ['textArchUp', 10800000],
  ['textArchDown', 0],
  ['textCircle', 10860000],
  ['textButton', 10800000],
  ['textArchUpPour', 10800000, 50000],
  ['textArchDownPour', 0, 50000],
  ['textCirclePour', 10860000, 50000],
  ['textButtonPour', 10800000, 50000],
  ['textCurveUp', 45977],
  ['textCurveDown', 43477],
  ['textCascadeUp', 44444],
  ['textCascadeDown', 44444],
  ['textWave1', 13005, 0],
  ['textWave2', 13005, 0],
  ['textDoubleWave1', 6500, 0],
  ['textWave4', 6500, 0],
  ['textInflate', 13634],
  ['textDeflate', 18750],
  ['textInflateBottom', 68083],
  ['textDeflateBottom', 53125],
  ['textInflateTop', 31917],
  ['textDeflateTop', 46875],
  ['textDeflateInflate', 28028],
  ['textDeflateInflateDeflate', 28028],
  ['textFadeRight', 33333],
  ['textFadeLeft', 33333],
  ['textFadeUp', 33333],
  ['textFadeDown', 33333],
  ['textSlantUp', 55556],
  ['textSlantDown', 44444],
  ['textCanUp', 85713],
  ['textCanDown', 14287],
];

(engine && engine.name === 'rust' ? describe : describe.skip)('the WordArt of an .xls', () => {
  describe('from an .xlsx, by LibreOffice', () => {
    let original;
    let saved;
    let workbook;

    before(async () => {
      original = allOf(await xmlOf(read('word-art.xlsx')));
      workbook = await load(read('word-art.xls'));
      saved = allOf(await xmlOf(await workbook.xlsx.writeBuffer()));
    });

    it('is all there, with its words', () => {
      expect(workbook.warnings).to.deep.equal([]);
      expect(original.size).to.equal(80);
      expect([...saved.keys()]).to.deep.equal([...original.keys()]);
      original.forEach((xml, name) => expect(wordsOf(saved.get(name)), name).to.deep.equal(wordsOf(xml)));
    });

    it('has the same form, with the same handles', () => {
      original.forEach((xml, name) => {
        const [[form, handles], [other, others]] = [warpOf(xml), warpOf(saved.get(name))];
        expect(other).to.equal(form);
        expect(others, name).to.have.length(handles.length);
        // an .xls has them in parts of 21600
        handles.forEach((value, i) => expect(others[i], name).to.be.closeTo(value, 5));
      });
    });

    it('has the same font, colors and line', () => {
      const looksOf = xml => [
        ...['sz', 'b', 'i'].map(name => attribute(xml, 'a:rPr', name)),
        xml.match(/srgbClr val="\w+"/g),
        attribute(xml, 'a:latin', 'typeface'),
        attribute(xml, 'a:pPr', 'algn'),
        attribute(xml, 'a:bodyPr', 'wrap'),
      ];
      original.forEach((xml, name) => expect(looksOf(saved.get(name)), name).to.deep.equal(looksOf(xml)));
    });

    it('is the same after it is read and saved again', async () => {
      const again = await load(await workbook.xlsx.writeBuffer());
      again.worksheets[0].getCell('A1').value = 1;
      const other = allOf(await xmlOf(await again.xlsx.writeBuffer()));
      expect(again.warnings).to.deep.equal([]);
      saved.forEach((xml, name) => expect(other.get(name)).to.equal(xml));
    });
  });

  it('has the usual handles of an .xls if it does not say them', async () => {
    const shapes = USUAL.map(([name], i) => art(136 + i, [[896, wide(name)]], {object: X.object(30, i + 1)}));
    const {xml, warnings} = await save(shapes);
    expect(warnings).to.deep.equal([]);
    const all = allOf(xml);
    USUAL.forEach(([name, ...handles]) => expect(warpOf(all.get(name))).to.deep.equal([name, handles]));
  });

  it('has a deflated form by the shorter side, as in an .xlsx', async () => {
    const tall = [2, 1, 0, 1, 0, 2, 0, 21, 0];
    const list = await Promise.all(
      [161, 163, 165].map(async type => {
        const {xml, warnings} = await save([art(type, [[327, 5400]], {anchor: tall})]);
        // an .xlsx cannot have the first two so deep
        expect(warnings).to.deep.equal(type === 165 ? [] : [['shapeParts', 1]]);
        const [cx, cy] = ['cx', 'cy'].map(name => Number(attribute(xml, 'a:ext', name)));
        expect(cy).to.be.above(cx);
        return [warpOf(xml)[1][0], cy / cx];
      })
    );
    expect(list[0][0]).to.equal(37500);
    expect(list[1][0]).to.equal(100000);
    expect(list[2][0]).to.equal(25000);
    const {xml} = await save([art(161, [[327, 1080]], {anchor: [2, 1, 0, 1, 0, 2, 0, 7, 0]})]);
    const [cx, cy] = ['cx', 'cy'].map(name => Number(attribute(xml, 'a:ext', name)));
    expect(cy).to.be.above(cx);
    expect(warpOf(xml)[1][0]).to.be.closeTo((5000 * cy) / cx, 1);
  });

  it('has the look of its letters, and the box around them has none', async () => {
    const looks = [
      [195, 24 * ONE],
      [196, 1.2 * ONE],
      [197, wide('Impact')],
      [385, 0x0000ff],
      [448, 0xff0000],
      [459, 12700],
      [513, 0x808080],
      [575, 0x20002],
      flags(STRIKE, SMALL, UNDERLINE, ITALIC, BOLD, SAME_HEIGHT, KERN, WORDS),
    ];
    const {xml, warnings} = await save([art(136, looks)]);
    // the room between the letters is only close
    expect(warnings).to.deep.equal([['shapeParts', 1]]);
    expect((await save([art(136, looks.filter(([id]) => id !== 196))])).warnings).to.deep.equal([]);
    expect(xml).to.include('</a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></xdr:spPr>');
    expect(xml).to.include(
      '<a:rPr sz="2400" b="1" i="1" u="sng" strike="sngStrike" kern="10" cap="small" spc="480" normalizeH="1">' +
        '<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:round/></a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:effectLst>'
    );
    expect(xml).to.include('</a:effectLst><a:latin typeface="Impact"/>');
    expect(xml).to.include('name="WordArt 1"');
  });

  it('has its lines, their place, and letters over letters', async () => {
    const shapes = [0, 1, 2, 3, 4, 5].map(align => art(136, [[192, wide('a & b\r\nc\rd\n\ne\r\n')], [194, align], [896, wide(`A${align}`)]], {object: X.object(30, align + 1)}));
    shapes.forEach(shape => shape.props.shift());
    const {xml, warnings} = await save([
      ...shapes,
      art(136, [flags(VERTICAL), [896, wide('Down')]], {object: X.object(30, 7)}),
      art(136, [flags(VERTICAL, REVERSE), [896, wide('Back')]], {object: X.object(30, 8)}),
    ]);
    expect(warnings).to.deep.equal([]);
    const all = allOf(xml);
    expect(wordsOf(all.get('A1'))).to.deep.equal(['a &amp; b', 'c', 'd', 'e']);
    expect(all.get('A1').match(/<a:p>/g)).to.have.length(5);
    expect([0, 1, 2, 3, 4, 5].map(i => attribute(all.get(`A${i}`), 'a:pPr', 'algn'))).to.deep.equal(['dist', 'ctr', 'l', 'r', 'dist', 'just']);
    expect(['A1', 'Down', 'Back'].map(name => attribute(all.get(name), 'a:bodyPr', 'vert'))).to.deep.equal([undefined, 'wordArtVert', 'wordArtVertRtl']);
  });

  it('turns, and is upside down and not in a mirror', async () => {
    const turnOf = async (turn, more) => {
      const {xml, warnings} = await save([art(136, [[4, turn * ONE]], {flags: 0xa00 + more})]);
      return [...['rot', 'flipH', 'flipV'].map(name => attribute(xml, 'a:xfrm', name)), warnings];
    };
    expect(await turnOf(90, 0)).to.deep.equal(['5400000', undefined, undefined, []]);
    expect(await turnOf(0, 0xc0)).to.deep.equal(['10800000', undefined, undefined, []]);
    expect(await turnOf(180, 0xc0)).to.deep.equal([undefined, undefined, undefined, []]);
    // Excel may not show the letters of an .xlsx in a mirror
    expect(await turnOf(0, 0x40)).to.deep.equal([undefined, '1', undefined, [['shapeParts', 1]]]);
    expect(await turnOf(0, 0x80)).to.deep.equal([undefined, undefined, '1', [['shapeParts', 1]]]);
  });

  it('is in a group, with a link and a name', async () => {
    const child = art(172, [[896, wide('Title')], [897, wide('It is big')]], {anchor: undefined, child: [0, 0, 50, 100], flags: 0xa02, object: X.object(30, 2)});
    const {xml, warnings} = await save([{children: [child], box: [0, 0, 100, 100], anchor, object: X.object(0, 1)}]);
    expect(warnings).to.deep.equal([]);
    expect(xml).to.match(/<xdr:grpSp>[^]*name="Title" descr="It is big"[^]*prst="textSlantUp"[^]*<\/xdr:grpSp>/);
  });

  it('gives a warning for what an .xlsx does not have', async () => {
    const lost = async shape => (await save([shape])).warnings;
    // the old forms that nobody has any more: only the flat one is all there
    expect(await lost(art(24))).to.deep.equal([]);
    expect(await lost(art(31))).to.deep.equal([['shapeParts', 1]]);
    expect((await save([art(31)])).xml).to.match(/prst="textNoShape"[^]*<a:t>Big</);
    // in 3D
    expect(await lost(art(136, [[703, 0x80008]]))).to.deep.equal([['shapeParts', 1]]);
    // words in a form that is not for them
    const {xml, warnings} = await save([art(1, [flags(WORDS)])]);
    expect(warnings).to.deep.equal([['shapeParts', 1]]);
    expect(xml).to.include('prst="rect"');
    // two texts
    expect(await lost(art(136, [], {text: X.boxText('Big')}))).to.deep.equal([]);
    expect(await lost(art(136, [], {text: X.boxText('Small')}))).to.deep.equal([['shapeParts', 1]]);
    // a handle after the end that an .xlsx has for it, and one at the end that an .xls has
    expect(await lost(art(136, [[327, 21000]]))).to.deep.equal([['shapeParts', 1]]);
    expect(await lost(art(142, [[327, 21600]]))).to.deep.equal([]);
    expect(await lost(art(170, [[327, 10800]]))).to.deep.equal([]);
    // nothing to show
    expect(await lost({...art(136), props: []})).to.deep.equal([['shapes', 1]]);
    expect(await lost({...art(136), props: [[192, 7]]})).to.deep.equal([['shapes', 1]]);
    expect(await lost({...art(136), props: [[192, wide('\r\n')]]})).to.deep.equal([['shapes', 1]]);
    // a text and no words
    const other = await save([{...art(136), props: [], text: X.boxText('Text')}]);
    expect(other.warnings).to.deep.equal([['shapeParts', 1]]);
    expect(wordsOf(other.xml)).to.deep.equal(['Text']);
  });

  it('that is damaged is still an .xlsx', async () => {
    const big = [0x7fffffff, 0x80000000];
    const list = [136, 144, 148, 151, 156, 161, 163].flatMap(type =>
      big.map(value => art(type, [327, 328, 194, 195, 196, 197, 459].map(id => [id, value])))
    );
    list.forEach((shape, i) => (shape.object = X.object(30, i + 1)));
    const {xml} = await save(list);
    expect(xml).not.to.match(/NaN|Infinity|undefined|e\+/);
    [...xml.matchAll(/ sz="(\d+)"/g)].forEach(([, size]) => expect(Number(size)).to.be.within(100, 400000));
    [...xml.matchAll(/ spc="(-?\d+)"/g)].forEach(([, size]) => expect(Number(size)).to.be.within(-400000, 400000));
    [...xml.matchAll(/fmla="val (-?\d+)"/g)].forEach(([, value]) => expect(Number(value)).to.be.within(-10000, 21599999));
  });

  it('with many lines has the look of all of them once', async () => {
    const lines = Array.from({length: 5000}, (_, i) => `${i}`);
    const {saved, xml, warnings} = await save([{...art(136), props: [[192, wide(lines.join('\r'))], [194, 2], [197, wide('F'.repeat(200))]]}]);
    expect(warnings).to.deep.equal([]);
    expect(wordsOf(xml)).to.deep.equal(lines);
    expect(xml.match(/<a:latin/g)).to.have.length(1);
    expect(xml).to.include('<a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="3600"');
    expect((await load(saved)).warnings).to.deep.equal([]);
  });
});
