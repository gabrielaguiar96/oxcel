// The shapes and text boxes of an .xls, and that they are in the .xlsx that comes out.
//
// LibreOffice made the .xls of shapes.xlsx and of presets.fods. It writes the forms of the second one
// with the numbers of Excel 97, and not those of the first. What it does not write is here as records.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;
const DATA = path.join(__dirname, 'data/xls');
const ONE = 65536;

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const read = name => fs.readFileSync(path.join(DATA, name));
const drawingsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files).filter(name => /^xl\/drawings\/drawing\d+\.xml$/.test(name));
  const texts = await Promise.all(names.map(name => zip.files[name].async('string')));
  const rels = zip.files['xl/drawings/_rels/drawing1.xml.rels'];
  return {texts, zip, rels: rels && (await rels.async('string'))};
};
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);

const find = (text, tag) => (new RegExp(`<${tag}(?:\\s[^>]*)?(?:/>|>[^]*?</${tag}>)`).exec(text) || [])[0];
const attributesOf = text => {
  const result = {};
  const [tag = ''] = /^<[^>]*>/.exec(text || '') || [];
  tag.replace(/([\w:]+)="([^"]*)"/g, (_all, name, value) => (result[name] = value));
  return result;
};
const numbersOf = (text, tag) => Object.values(attributesOf(find(text, tag))).map(Number);

// all the shapes by their name: the whole XML of each one, and of a group without those in it
const shapesOf = xml => {
  const shapes = {};
  const anchors = xml.match(/<xdr:twoCellAnchor[^]*?<\/xdr:twoCellAnchor>/g) || [];
  anchors.forEach(anchor => {
    (anchor.match(/<xdr:(sp|cxnSp|pic)[ >][^]*?<\/xdr:\1>|<xdr:nvGrpSpPr>[^]*?<\/xdr:grpSpPr>/g) || []).forEach(shape => {
      shapes[attributesOf(find(shape, 'xdr:cNvPr')).name] = {anchor, xml: shape};
    });
  });
  return shapes;
};

const RUN = /<a:r>[^]*?<\/a:r>/g;
// [text, size, bold, italic, underlined, color, font] for each piece, by paragraph
const textOf = xml =>
  (find(xml, 'xdr:txBody').match(/<a:p>[^]*?<\/a:p>/g) || []).map(paragraph =>
    (paragraph.match(RUN) || []).map(run => {
      const {sz, b = '0', i = '0', u = 'none'} = attributesOf(find(run, 'a:rPr'));
      return [/<a:t>([^<]*)/.exec(run)[1], sz, b, i, u, attributesOf(find(run, 'a:srgbClr')).val, attributesOf(find(run, 'a:latin')).typeface];
    })
  );

const save = async (records, more) => {
  const workbook = await load(X.file(records, more));
  const {texts, zip, rels} = await drawingsOf(await workbook.xlsx.writeBuffer());
  return {workbook, xml: texts[0] || '', shapes: shapesOf(texts[0] || ''), zip, rels};
};

const anchor = [2, 1, 512, 2, 128, 3, 0, 6, 0];
const wide = text => Buffer.from(`${text}\0`, 'utf16le');
const box = (props, more = {}) => ({type: 1, anchor, props: [[896, wide('It')], ...props], object: X.object(2, 1), ...more});

(engine && engine.name === 'rust' ? describe : describe.skip)('the shapes of an .xls', () => {
  describe('from an .xlsx, by LibreOffice', () => {
    let original;
    let saved;
    let workbook;

    before(async () => {
      workbook = await load(read('shapes.xls'));
      saved = (await drawingsOf(await workbook.xlsx.writeBuffer())).texts.map(shapesOf);
      original = (await drawingsOf(read('shapes.xlsx'))).texts.map(shapesOf);
    });

    it('are all there, with their names, in the same order and place', () => {
      original.forEach((shapes, i) => {
        // one that is turned begins above the sheet, and LibreOffice does not write it
        const names = Object.keys(shapes).filter(name => !shapes[name].anchor.includes('"Turned group"'));
        expect(Object.keys(saved[i])).to.have.members(names);
        names.forEach(name => {
          const [one, other] = [shapes[name].anchor, saved[i][name].anchor];
          // LibreOffice does not write where a group that is turned is
          if (/30 degrees/.test(one)) return;
          ['xdr:from', 'xdr:to'].forEach(corner => {
            const placeOf = text => {
              const [col, colOff, row, rowOff] = find(text, corner).match(/>-?\d+</g).map(n => Number(n.slice(1, -1)));
              return [col + colOff / 609600, row + rowOff / 190500];
            };
            placeOf(one).forEach((place, k) => expect(place, `${name} ${corner}`).to.be.closeTo(placeOf(other)[k], 0.02));
          });
        });
      });
    });

    it('have the same text, with its fonts, colors and place', () => {
      ['Centered', 'Link', 'Hidden', 'Absolute', 'One cell'].forEach(name => {
        expect(textOf(saved[0][name].xml), name).to.deep.equal(textOf(original[0][name].xml));
      });
      // LibreOffice has another font for the letters of Asia
      const [[one, two], [three, asia]] = [saved, original].map(list => {
        const lines = textOf(list[0].Fonts.xml);
        const [last] = lines.splice(-1);
        return [lines, last];
      }).reduce(([a, b], [c, d]) => [[a, c], [b, d]]);
      expect(one).to.deep.equal(two);
      expect(three.map(([text]) => text).join('')).to.equal(asia.map(([text]) => text).join(''));
      expect(textOf(saved[2].Deep.xml)[0][0][0]).to.equal('Deep');
      const body = attributesOf(find(saved[0].Centered.xml, 'a:bodyPr'));
      expect(body).to.include({anchor: 'ctr', wrap: 'square', lIns: '180000', tIns: '90000', rIns: '36000', bIns: '18000'});
      expect(attributesOf(find(saved[0].Centered.xml, 'a:pPr')).algn).to.equal('ctr');
      expect(attributesOf(find(saved[0].Up.xml, 'a:pPr')).algn).to.equal('r');
      expect(attributesOf(find(saved[0].Up.xml, 'a:bodyPr')).anchor).to.equal('b');
    });

    it('have the same inside', () => {
      ['Fonts', 'Gradient', 'Clear'].forEach(name => {
        const fillOf = ({xml}) =>
          (/<\/a:prstGeom>(<a:(\w+)[ >][^]*?<\/a:\2>)/.exec(xml) || [])[1].replace(/ (rotWithShape|scaled)="\d"/g, '');
        expect(fillOf(saved[0][name]), name).to.equal(fillOf(original[0][name]));
      });
      expect(saved[0].Centered.xml).to.match(/<\/a:prstGeom><a:noFill\/><a:ln><a:noFill\/><\/a:ln>/);
      ['Picture inside', 'Pattern'].forEach(name => {
        expect(saved[0][name].xml).to.match(/<a:blipFill><a:blip [^>]*r:embed="rId\d+"\/>/);
      });
      const {dist, dir} = attributesOf(find(saved[0].Shadow.xml, 'a:outerShdw'));
      expect(Number(dist)).to.be.closeTo(107763, 400);
      expect(Number(dir)).to.be.closeTo(2700000, 30000);
      expect(find(saved[0].Shadow.xml, 'a:effectLst')).to.include('808080');
    });

    it('move and hide as they did, and have their link', async () => {
      const editAs = name => attributesOf(saved[0][name].anchor).editAs;
      expect([editAs('Fonts'), editAs('Absolute')]).to.deep.equal(['absolute', 'absolute']);
      expect(attributesOf(find(saved[0].Hidden.xml, 'xdr:cNvPr')).hidden).to.equal('1');
      expect(attributesOf(find(saved[0].Fonts.xml, 'xdr:cNvPr')).hidden).to.equal(undefined);
      expect(saved[0].Link.xml).to.match(/<a:hlinkClick [^>]*r:id="rId\d+"/);
    });

    it('have the same lines, with their ends', () => {
      const lines = saved[1];
      expect(find(lines.Arrow.xml, 'a:ln')).to.match(/w="28\d{3}"/).and.to.include('FF0000').and.to.include('prstDash');
      expect(attributesOf(find(lines.Arrow.xml, 'a:headEnd'))).to.deep.equal({type: 'oval', w: 'lg', len: 'sm'});
      expect(attributesOf(find(lines.Arrow.xml, 'a:tailEnd'))).to.deep.equal({type: 'triangle', w: 'med', len: 'lg'});
      expect(attributesOf(find(lines['Turned over'].xml, 'a:xfrm'))).to.deep.equal({flipV: '1'});
      expect(attributesOf(find(lines['Turned over'].xml, 'a:ln')).cap).to.equal('rnd');
      ['Plain', 'Arrow', 'Turned over', 'Elbow', 'Curve'].forEach(name => expect(lines[name].xml).to.match(/^<xdr:cxnSp /));
      const prst = name => attributesOf(find(lines[name].xml, 'a:prstGeom')).prst;
      expect([prst('Elbow'), prst('Curve')]).to.deep.equal(['bentConnector3', 'curvedConnector3']);
    });

    it('have groups in groups, and pictures in them', () => {
      const groups = saved[2];
      Object.keys(original[2])
        // LibreOffice turns each shape, and not the group
        .filter(name => !['30 degrees group', 'Deep turned'].includes(name) && !/30 degrees|"Turned group"/.test(original[2][name].anchor))
        .forEach(name => {
          ['a:off', 'a:ext'].forEach(tag => {
            const [one, other] = [original, saved].map(list => numbersOf(list[2][name].xml, tag));
            one.forEach((number, i) => expect(other[i], `${name} ${tag}`).to.be.closeTo(number, 60000));
          });
        });
      expect(groups['Pic in group'].xml).to.include('r:embed=');
      const {anchor: all} = groups.Deep;
      expect(all.match(/<xdr:grpSp>/g)).to.have.length(2);
      expect(all.match(/<\/xdr:grpSp>/g)).to.have.length(2);
    });

    it('say that LibreOffice left out the form of some of them', () => {
      const lost = workbook.warnings.map(({feature, worksheet, count}) => [feature, worksheet, count]);
      expect(lost).to.deep.equal([['shapeParts', 'Text', 4], ['shapeParts', 'Lines', 3], ['shapeParts', 'Groups', 5]]);
    });
  });

  describe('with the forms of Excel 97, by LibreOffice', () => {
    // what the others are in an .xlsx, by its own code when it saves presets.fods as one
    const EXPECTED = {
      'isosceles-triangle': ['triangle', 30000],
      octagon: ['octagon', 18519],
      cross: ['plus', 34722],
      cube: ['cube', 37037],
      ring: ['donut', 13889],
      'up-arrow': ['upArrow', 44444, 37037],
      'down-arrow': ['downArrow', 44444, 35185],
      'up-down-arrow': ['upDownArrow', 44444, 32407],
      'rectangular-callout': ['wedgeRectCallout', -63889, 65741],
      'round-rectangular-callout': ['wedgeRoundRectCallout', -63889, 65741, 16667],
      'round-callout': ['wedgeEllipseCallout', 61111, -68519],
      'cloud-callout': ['cloudCallout', -63889, 65741],
      'quad-bevel': ['bevel', 18519],
      smiley: ['smileyFace', -4653],
      sun: ['sun', 32407],
      'bracket-pair': ['bracketPair', 27778],
      'brace-pair': ['bracePair', 13889],
      'block-arc': ['blockArc', 10800000, 0, 31481],
      'line-callout-1': ['borderCallout1', 23148, -6944, 106481, -32407],
      star5: ['star5'],
      lightning: ['lightningBolt'],
      diamond: ['diamond'],
      'right-triangle': ['rtTriangle'],
      bang: ['irregularSeal2'],
      'mso-spt190': ['actionButtonHome'],
      'flowchart-terminator': ['flowChartTerminator'],
    };
    let shapes;
    let free;
    let workbook;

    before(async () => {
      workbook = await load(read('presets.xls'));
      [shapes, free] = (await drawingsOf(await workbook.xlsx.writeBuffer())).texts.map(shapesOf);
    });

    it('are all in the .xlsx', () => {
      const names = read('presets.fods').toString().match(/draw:custom-shape draw:name="[^"]*"/g);
      expect(Object.keys(shapes)).to.have.length(names.length);
      // LibreOffice does not write the number of these
      expect(warningsOf(workbook)).to.deep.equal([['shapeParts', 6]]);
    });

    it('have the names and the handles of an .xlsx', () => {
      Object.keys(EXPECTED).forEach(name => {
        const [prst, ...handles] = EXPECTED[name];
        const {xml} = shapes[name];
        expect(attributesOf(find(xml, 'a:prstGeom')).prst, name).to.equal(prst);
        const values = (xml.match(/fmla="val -?\d+/g) || []).map(text => Number(text.slice(10)));
        expect(values, name).to.have.length(handles.length);
        // the box is not the same to the last point
        handles.forEach((value, i) => expect(values[i], name).to.be.closeTo(value, 5));
      });
    });

    it('have both numbers of a hexagon, or Excel repairs the file', () => {
      expect(shapes.hexagon.xml).to.match(/<a:avLst><a:gd name="adj" fmla="val \d+"\/><a:gd name="vf" fmla="val 115470"\/><\/a:avLst>/);
    });

    it('have the lines of the file if it has them, and not only a number', () => {
      expect(find(shapes.heart.xml, 'a:path')).to.match(/^<a:path w="21600" h="21600"/).and.to.include('<a:pt x="10800" y="21599"/>');
    });

    it('have handles that count from the shorter side', () => {
      const valuesOf = name => shapes[name].xml.match(/fmla="val -?\d+/g).map(text => Number(text.slice(10)));
      const [cx, cy] = numbersOf(shapes.parallelogram.xml, 'a:ext');
      const ratio = (cx / cy) * 100000;
      [
        ['parallelogram', 8000 / 21600],
        ['trapezoid', 7000 / 21600],
        ['hexagon', 7000 / 21600],
        ['chevron', 7600 / 21600],
        ['pentagon-right', 6600 / 21600],
      ].forEach(([name, part]) => expect(valuesOf(name)[0], name).to.be.closeTo(part * ratio, 300));
      const [thick, long] = valuesOf('right-arrow');
      expect(thick).to.be.closeTo((3300 / 10800) * 100000, 2);
      expect(long).to.be.closeTo((7600 / 21600) * ratio, 300);
      // the short side of this one is at the bottom
      expect(attributesOf(find(shapes.trapezoid.xml, 'a:xfrm')).flipV).to.equal('1');
    });

    it('turn, and change their sides', () => {
      const turnOf = name => attributesOf(find(shapes[name].xml, 'a:xfrm'));
      expect(turnOf('30 degrees')).to.deep.equal({rot: '1800000'});
      expect(turnOf('200 degrees')).to.deep.equal({rot: '12000000'});
      expect(turnOf('Flipped')).to.deep.equal({flipH: '1'});
      expect(turnOf('Upside down')).to.deep.equal({flipV: '1'});
      // LibreOffice writes the same numbers when it saves presets.fods as an .xlsx
      expect(turnOf('90 flipped')).to.deep.equal({rot: '16200000', flipH: '1'});
    });

    it('have the lines that the user drew', () => {
      const pathOf = name => find(free[name].xml, 'a:pathLst');
      const points = name => (pathOf(name).match(/x="-?\d+" y="-?\d+"/g) || []).map(text => text.match(/-?\d+/g).map(Number));
      const near = (name, list) => {
        expect(points(name), name).to.have.length(list.length);
        points(name).forEach((point, i) => point.forEach((n, k) => expect(n, name).to.be.closeTo(list[i][k], 2)));
      };
      expect(attributesOf(find(pathOf('Polygon'), 'a:path'))).to.deep.equal({w: '4002', h: '2002'});
      near('Polygon', [[0, 2000], [1000, 0], [4000, 500], [3000, 2000], [0, 2000]]);
      near('Polyline', [[0, 2000], [1000, 0], [2000, 2000], [4000, 0]]);
      near('Open path', [[0, 0], [1000, 0], [1000, 2000], [2000, 2000], [4000, 0]]);
      expect(pathOf('Open path').match(/<a:(\w+To)>/g)).to.deep.equal(['<a:moveTo>', '<a:cubicBezTo>', '<a:lnTo>']);
      expect(free.Polyline.xml).to.include('</a:custGeom><a:noFill/><a:ln w="18000"');
      expect(free.Ellipse.xml).to.include('prst="ellipse"');
      expect(free.Line.xml).to.match(/^<xdr:cxnSp /).and.to.include('prst="line"').and.to.include('flipV="1"');
      expect(free.Three.anchor.match(/<xdr:grpSp>/g)).to.have.length(2);
    });
  });

  describe('records that LibreOffice does not write', () => {
    it('a text box of Excel, with the usual colors and margins', async () => {
      const font = (more, color) => X.font('Arial', {...more, color});
      const globals = [font({}, 0x7fff), font({weight: 700, height: 360}, 10), X.xf()];
      const usual = X.usualShape([[191, 0x80008], [385, 0x8000041], [448, 0x8000040]]);
      const text = X.boxText('Notes\nof\n\n', [[0, 1], [5, 0], [10, 0]], 0x212);
      const shape = {type: 202, anchor, props: [[133, 1], [191, 0xa0008], [447, 0x100000]], object: X.object(6, 7), text};
      const {workbook, shapes} = await save([X.drawing([shape])], {globals: [...globals, usual]});
      expect(warningsOf(workbook)).to.deep.equal([]);
      const {xml} = shapes['Text Box 7'];
      expect(xml).to.include('<xdr:cNvSpPr txBox="1"/>');
      expect(xml).to.include('</a:prstGeom><a:noFill/><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/>');
      expect(textOf(xml)).to.deep.equal([[['Notes', '1800', '1', '0', 'none', 'FF0000', 'Arial']], [['of', '1000', '0', '0', 'none', '000000', 'Arial']], [], []]);
      // an empty line is as high as its font
      expect(xml.match(/<a:endParaRPr sz="1000"/g)).to.have.length(2);
      const {lIns, tIns, rIns, bIns} = attributesOf(find(xml, 'a:bodyPr'));
      expect([lIns, tIns, rIns, bIns]).to.deep.equal(['45720', '41148', '0', '0']);
    });

    it('a shape with a white inside and a black line if it says nothing', async () => {
      const {xml} = await save([X.drawing([box([])])]);
      expect(xml).to.include('<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/>');
    });

    it('a text that goes up, down or letter over letter', async () => {
      const text = X.boxText('up');
      const turned = turn => {
        const copy = Buffer.from(text);
        copy.writeUInt16LE(turn, 6);
        return copy;
      };
      const list = [0, 1, 2, 3].map(turn => box([[896, wide(`T${turn}`)]], {text: turned(turn), object: X.object(2, turn + 1)}));
      const {shapes} = await save([X.drawing(list)]);
      const vert = [0, 1, 2, 3].map(turn => attributesOf(find(shapes[`T${turn}`].xml, 'a:bodyPr')).vert);
      expect(vert).to.deep.equal([undefined, 'wordArtVert', 'vert270', 'vert']);
    });

    it('a macro, the cell of a text, a link, and what the user may not do', async () => {
      const names = [record(0x18, u16(0x0e), u8(0, 3), u16(0, 0, 0), u8(0, 0, 0, 0), X.characters('Run'))];
      const formula = (...tokens) => cat(u16(tokens.length), u32(0), u8(...tokens));
      const more = [u16(4, 12), formula(0x23, 1, 0, 0, 0), u8(0)];
      const link = formula(0x24, 4, 0, 1, 0);
      const text = cat(record(0x1b6, u16(0x12, 0, 0, 0, 0, 0, 0, 0), u16(link.length), link));
      const URL = Buffer.from('d0c9ea79f9bace118c8200aa004ba90b0200000003000000e0c9ea79f9bace118c8200aa004ba90b', 'hex');
      const target = wide('https://example.com/?a=1&b=2');
      const props = [[127, 0x00800080], [897, wide('For the blind')], [898, cat(URL, u32(target.length), target)], [909, wide('Go')], [959, 0x20002]];
      const shape = box(props, {object: X.object(2, 1, {flags: 0x2000, more}), text});
      const {workbook, xml, rels} = await save([X.drawing([shape])], {globals: [X.font('Arial'), X.xf()], after: names});
      expect(warningsOf(workbook).filter(([name]) => name === 'shapeParts')).to.deep.equal([]);
      expect(xml).to.include('<xdr:sp macro="[0]!Run" textlink="$B$5">');
      expect(attributesOf(find(xml, 'xdr:cNvPr'))).to.include({name: 'It', descr: 'For the blind', hidden: '1'});
      expect(xml).to.include('<a:spLocks noChangeAspect="1"/>');
      expect(xml).to.include('<xdr:clientData fLocksWithSheet="0" fPrintsWithSheet="0"/>');
      expect(attributesOf(find(xml, 'a:hlinkClick')).tooltip).to.equal('Go');
      expect(rels).to.include('Target="https://example.com/?a=1&amp;b=2" TargetMode="External"');
    });

    it('a link to a name that an .xlsx cannot have', async () => {
      const name = record(0x18, u16(0), u8(0, 7), u16(3, 0, 0), u8(0, 0, 0, 0), X.characters('Tax2010'), u8(0x1e, 5, 0));
      const linkTo = async text => {
        const target = wide(text);
        const link = cat(Buffer.from('d0c9ea79f9bace118c8200aa004ba90b', 'hex'), u32(2, 8, target.length / 2), target);
        return (await save([X.drawing([box([[898, link]])])], {after: [name]})).rels;
      };
      expect(await linkTo('TAX2010')).to.include('Target="#_Tax2010"');
      expect(await linkTo('Sheet1!TAX2010')).to.include('Target="#Sheet1!_Tax2010"');
    });

    it('the cell of a text follows a sheet with a new name', async () => {
      const tokens = cat(u16(7), u32(0), u8(0x3a, 0, 0, 4, 0, 1, 0), u8(0));
      const text = record(0x1b6, u16(0x12, 0, 0, 0, 0, 0, 0, 0), u16(tokens.length), tokens);
      const after = [record(0x1ae, u16(1, 0x401)), record(0x17, u16(1, 0, 0, 0))];
      const workbook = await load(X.file([X.drawing([box([], {text})])], {after}));
      workbook.worksheets[0].name = 'New name';
      const {texts} = await drawingsOf(await workbook.xlsx.writeBuffer());
      expect(texts[0]).to.match(/ textlink="(?:'|&apos;)New name(?:'|&apos;)!\$B\$5"/);
    });

    it('a line that holds on to two shapes, one of them after it', async () => {
      const list = [
        {type: 1, id: 1030, anchor, object: X.object(2, 1)},
        {type: 34, id: 1031, flags: 0xb00, anchor, object: X.object(1, 2), props: [[327, 5400]]},
        {type: 3, id: 1040, anchor, object: X.object(3, 9)},
        {type: 32, id: 1041, flags: 0xb00, anchor, object: X.object(1, 10)},
      ];
      const rules = [{line: 1031, from: [1030, 3], to: [1040, 2]}, {line: 1041, from: [0, 0], to: [9999, 1]}];
      const {workbook, xml, shapes} = await save([X.drawing(list, rules)]);
      const idOf = name => attributesOf(find(shapes[name].xml, 'xdr:cNvPr')).id;
      expect(xml).to.include(`<a:stCxn id="${idOf('Rectangle 1')}" idx="3"/><a:endCxn id="${idOf('Oval 9')}" idx="2"/>`);
      expect(xml).to.include('<a:gd name="adj1" fmla="val 25000"/>');
      // the other shape is not there
      expect(warningsOf(workbook)).to.deep.equal([['shapeParts', 1]]);
    });

    it('a group that is turned, with what is in it', async () => {
      const inside = (id, child, more) => ({type: 13, child, flags: 0xa02, object: X.object(30, id), props: [[896, wide(`S${id}`)]], ...more});
      const inner = {
        children: [inside(4, [0, 0, 50, 100]), inside(5, [50, 0, 100, 100], {props: [[4, 90 * ONE], [896, wide('S5')]]})],
        box: [0, 0, 100, 100],
        child: [500, 0, 1000, 500],
        flags: 0x203,
        object: X.object(0, 3),
      };
      const group = {
        children: [inside(2, [0, 0, 500, 500]), inner, inside(6, [0, 500, 500, 1000], {type: 201, object: X.object(7, 6)})],
        box: [0, 0, 1000, 1000],
        anchor: [2, 0, 0, 0, 0, 2, 0, 20, 0],
        props: [[4, 90 * ONE]],
        object: X.object(0, 1),
      };
      const {workbook, xml, shapes} = await save([X.drawing([group])]);
      expect(warningsOf(workbook)).to.deep.equal([['controlParts', 1]]);
      // two columns and twenty rows, on its side
      const [cx, cy] = [2 * 609600, 20 * 161925];
      const {xml: own} = shapes['Group 1'];
      expect(find(own, 'a:xfrm')).to.include('rot="5400000"');
      expect(numbersOf(own, 'a:ext')).to.deep.equal([cy, cx]);
      expect(numbersOf(own, 'a:off')).to.deep.equal([(cx - cy) / 2, (cy - cx) / 2]);
      expect([numbersOf(own, 'a:chOff'), numbersOf(own, 'a:chExt')]).to.deep.equal([numbersOf(own, 'a:off'), numbersOf(own, 'a:ext')]);
      expect(numbersOf(shapes.S2.xml, 'a:ext')).to.deep.equal([cy / 2, cx / 2]);
      expect(numbersOf(shapes.S4.xml, 'a:ext')).to.deep.equal([cy / 4, cx / 2]);
      // its place is the one that it has on its side
      expect(numbersOf(shapes.S5.xml, 'a:ext')).to.deep.equal([cx / 2, cy / 4]);
      // with the button, that is out of the group
      expect(xml.match(/<xdr:sp /g)).to.have.length(4);
    });

    it('lines that are drawn with parts of circles and formulas', async () => {
      const geometry = (points, parts, more = []) => [[322, 1000], [323, 1000], [324, 4], [325, X.list(8, ...points)], [326, X.list(2, ...parts)], ...more];
      const cases = {
        // the box of a circle, and from its right side down to its bottom
        Arc: geometry([0, 0, 1000, 1000, 1000, 500, 500, 1000], [0xa604, 0x8000]),
        Back: geometry([0, 0, 1000, 1000, 1000, 500, 500, 1000], [0xa404, 0x8000]),
        Whole: geometry([500, 500, 500, 250, 0, 360 * ONE], [0xa203, 0x8000]),
        Corner: geometry([0, 500, 500, 0, 1000, 500], [0x4000, 0xa802, 0x8000]),
        Square: geometry([0, 0, 500, 1000, 1000, 0], [0x4000, 0xa902, 0x6000, 0xab00, 0x8000]),
        // the middle, a third of the handle, and what comes of the two
        Formula: geometry(
          [-0x80000000, 0, 1000, -0x7ffffffe],
          [0x4000, 1, 0x8000],
          [[327, 900], [342, X.list(8, ...[[0x2000, 0x142, 0, 0], [0x2001, 0x147, 1, 3], [0xc000, 0, 0x400, 0x401]].flatMap(([how, a, b, c], i) => (i === 0 ? [0x2002 | (0x142 << 16), 0] : [how | (a << 16), b | (c << 16)])))]]
        ),
      };
      const names = Object.keys(cases);
      const {workbook, shapes} = await save([X.drawing(names.map((name, i) => ({type: 0, anchor, object: X.object(9, i + 1), props: [...cases[name], [896, wide(name)]]})))]);
      expect(warningsOf(workbook)).to.deep.equal([]);
      const pathOf = name => find(shapes[name].xml, 'a:pathLst').replace(/<\/?a:(pathLst|pt)>/g, '');
      const point = (x, y) => `<a:pt x="${x}" y="${y}"/>`;
      expect(pathOf('Arc')).to.include(`<a:moveTo>${point(1000, 500)}</a:moveTo><a:arcTo wR="500" hR="500" stAng="0" swAng="5400000"/>`);
      expect(pathOf('Back')).to.include('stAng="0" swAng="-16200000"');
      expect(pathOf('Whole')).to.include(`${point(1000, 500)}</a:moveTo><a:arcTo wR="500" hR="250" stAng="0" swAng="-21600000"/>`);
      expect(pathOf('Corner')).to.include(
        `<a:cubicBezTo>${point(0, 224)}${point(224, 0)}${point(500, 0)}</a:cubicBezTo>` +
          `<a:cubicBezTo>${point(776, 0)}${point(1000, 224)}${point(1000, 500)}</a:cubicBezTo>`
      );
      expect(pathOf('Square')).to.include(`stroke="0"><a:moveTo>${point(0, 0)}</a:moveTo><a:quadBezTo>${point(500, 1000)}${point(1000, 0)}</a:quadBezTo><a:close/>`);
      expect(pathOf('Formula')).to.include(`<a:moveTo>${point(500, 0)}</a:moveTo><a:lnTo>${point(1000, 200)}</a:lnTo>`);
    });

    it('a list whose size is without its first bytes', async () => {
      const points = X.list(4, ...[[0, 0], [100, 50]].map(([x, y]) => x | (y << 16)));
      const props = [[322, 100], [323, 100], [325, points], [326, X.list(2, 0x4000, 1, 0x8000)], [897, wide('After it')]];
      const drawing = X.drawing([box(props, {type: 0})]);
      const at = drawing.indexOf(u16(325 | 0x8000));
      expect(drawing.readUInt32LE(at + 2)).to.equal(points.length);
      drawing.writeUInt32LE(points.length - 6, at + 2);
      const {xml} = await save([drawing]);
      expect(xml).to.include('<a:pt x="100" y="50"/>');
      expect(attributesOf(find(xml, 'xdr:cNvPr')).descr).to.equal('After it');
    });

    it('a line with a pattern of its own, and a shadow', async () => {
      const props = [[448, 0xff0000], [449, 32768], [461, 4], [463, X.list(4, 3, 1, 1, 1)], [470, 1], [471, 1], [513, 0xff], [517, 0], [518, 12700], [575, 0x20002]];
      const {workbook, xml} = await save([X.drawing([box(props)])]);
      expect(warningsOf(workbook)).to.deep.equal([]);
      expect(find(xml, 'a:ln')).to.equal(
        '<a:ln w="9525" cap="sq" cmpd="tri"><a:solidFill><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:solidFill>' +
          '<a:custDash><a:ds d="300000" sp="100000"/><a:ds d="100000" sp="100000"/></a:custDash><a:miter lim="800000"/></a:ln>'
      );
      expect(attributesOf(find(xml, 'a:outerShdw'))).to.include({dist: '12700', dir: '5400000'});
      expect(find(xml, 'a:outerShdw')).to.include('FF0000');
    });

    it('patterns by their name, or by how dark they are', async () => {
      const dib = cat(u32(40, 8, 8), u16(1, 1), u32(0, 32, 0, 0, 2, 2), u32(0, 0xffffff), ...Array(8).fill(u8(3, 0, 0, 0)));
      const globals = [X.font('Arial'), X.xf(), X.pictures([{kind: 0xf01f, instance: 0x7a8, data: cat(Buffer.alloc(17), dib)}])];
      const list = ['Wide upward diagonal', '25%', '縞'].map((name, i) => box([[384, 1], [385, 255], [387, 0xff00], [390, 1], [391, wide(name)]], {object: X.object(2, i + 1)}));
      const {workbook, xml} = await save([X.drawing(list)], {globals});
      expect(xml.match(/<a:pattFill prst="\w+"/g).map(text => text.slice(18, -1))).to.deep.equal(['wdUpDiag', 'pct25', 'pct25']);
      expect(find(xml, 'a:pattFill')).to.match(/FF0000.*00FF00/);
      expect(warningsOf(workbook)).to.deep.equal([['shapeParts', 1]]);
      // without a name of its own, Excel 2003 has it in the text for the blind
      const other = await save([X.drawing([box([[384, 1], [390, 1], [897, wide('Weave')]])])], {globals});
      expect(other.xml).to.include('<a:pattFill prst="weave">');
      expect(warningsOf(other.workbook)).to.deep.equal([]);
    });

    it('those that are not read are in the warnings, and the others are there', async () => {
      // WordArt without words
      const words = {type: 136, anchor, props: [[896, wide('Nothing')]], object: X.object(30, 2)};
      const solid = box([[703, 0x80008]], {object: X.object(2, 3)});
      const gone = box([], {flags: 0xa08, object: X.object(2, 4)});
      const {workbook, xml} = await save([X.drawing([box([]), words, solid, gone])]);
      expect(warningsOf(workbook)).to.deep.equal([['shapes', 1], ['shapeParts', 1]]);
      expect(xml.match(/<xdr:sp /g)).to.have.length(2);
    });

    it('shapes with the same number get one each', async () => {
      const {xml} = await save([X.drawing([box([]), box([]), box([], {object: X.object(2, 0)})])]);
      const ids = xml.match(/<xdr:cNvPr id="\d+"/g);
      expect(new Set(ids).size).to.equal(3);
    });
  });

  describe('files that are hostile', () => {
    it('groups in groups, as many as there is room for', async () => {
      let shape = {type: 1, child: [0, 0, 9, 9], flags: 0xa02, object: X.object(2, 1)};
      for (let i = 0; i < 300; i++) {
        shape = {children: [shape], box: [0, 0, 9, 9], child: [0, 0, 9, 9], flags: 0x203, object: X.object(0, i + 2)};
      }
      const {workbook} = await save([X.drawing([{...shape, child: undefined, anchor}])]);
      // the others are in the warnings
      expect(warningsOf(workbook)).to.deep.equal([['shapes', 1]]);
    });

    it('fonts of a text that go back again and again', async () => {
      const text = 'x'.repeat(4000);
      const runs = Array.from({length: 1000}, (_, i) => [i % 2 ? 4000 : 0, 0]);
      const {xml} = await save([X.drawing([box([], {text: X.boxText(text, runs)})])]);
      expect(xml.length).to.be.below(20000);
    });

    // what `records` give with little room
    const errorOf = async (...given) => {
      const before = process.env.OXCEL_MAX_UNPACKED_MB;
      process.env.OXCEL_MAX_UNPACKED_MB = 16;
      try {
        return await load(X.file(...given)).then(() => 'none', ({message}) => message);
      } finally {
        if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
        else process.env.OXCEL_MAX_UNPACKED_MB = before;
      }
    };
    const LIMIT = /OXCEL_MAX_UNPACKED_MB changes the limit/;
    const many = (count, more) => X.drawing(Array.from({length: count}, (_, i) => box([], {object: X.object(2, i + 1), ...more})));
    const points = [[325, X.list(4, ...Array(8000).fill(0x10001))], [326, X.list(2, 0x4000, ...Array(32).fill(0xa7ff))]];

    it('more points than there is room for', async () => {
      expect(await errorOf([many(40, {type: 0, props: points})])).to.match(LIMIT);
    });

    it('more lines and fonts of a text than there is room for', async () => {
      expect(await errorOf([many(10, {text: X.boxText('\n'.repeat(4000))})])).to.match(LIMIT);
      expect(await errorOf([many(10, {text: X.boxText('\r'.repeat(4000))})])).to.match(LIMIT);
      const runs = Array.from({length: 1000}, (_, i) => [i, 0]);
      expect(await errorOf([many(10, {text: X.boxText('x'.repeat(1000), runs)})])).to.match(LIMIT);
    });

    it('a list that all the shapes have', async () => {
      const usual = X.usualShape([[897, wide('x'.repeat(4000))], ...points, [385, 0xff]]);
      const {xml} = await save([many(50, {type: 0})], {globals: [X.font('Arial'), X.xf(), usual]});
      expect(xml.match(/<a:srgbClr val="FF0000"/g)).to.have.length(50);
      expect(xml).not.to.include('xxx');
      expect(xml).not.to.include('<a:pt ');
    });

    it('more lines than points, and a size that is nothing', async () => {
      const parts = X.list(2, ...Array(2000).fill(0x1fff), ...Array(2000).fill(0x3fff));
      const drawn = box([[325, X.list(4, 0, 1, 2)], [326, parts]], {type: 0});
      const flat = box([[322, 0], [325, X.list(4, 0, 1, 2)]], {type: 0, object: X.object(2, 2)});
      const {workbook, xml} = await save([X.drawing([drawn, flat])]);
      expect(xml.match(/<xdr:sp /g)).to.have.length(2);
      expect(warningsOf(workbook)).to.deep.equal([['shapeParts', 1]]);
    });
  });
});
