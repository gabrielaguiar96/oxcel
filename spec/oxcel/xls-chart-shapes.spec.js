// What the user drew in a chart of an .xls, and that it is in the .xlsx that comes out.
//
// LibreOffice made chart-shapes.xls from chart-shapes.xlsx. What it does not write is here as records.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');
const C = require('./chart-records');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;
const DATA = path.join(__dirname, 'data/xls');
const MAIN = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PACKAGE = 937;
const BAR = C.group(0x1017, u16(0, 150, 0));

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const read = name => fs.readFileSync(path.join(DATA, name));
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);

const attribute = (xml, tag, name) => {
  const [text = ''] = new RegExp(`<${tag}[ />][^>]*`).exec(xml) || [];
  return (new RegExp(` ${name}="([^"]*)"`).exec(text) || [])[1];
};
// for each chart the XML of its shapes and the rels of that, as its rel says
const drawnOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const textOf = async name => (zip.files[name] ? zip.files[name].async('string') : '');
  const types = await textOf('[Content_Types].xml');
  const charts = Object.keys(zip.files).filter(name => /^xl\/charts\/chart\d+\.xml$/.test(name));
  return Promise.all(
    charts.map(async name => {
      const xml = await textOf(name);
      const rels = await textOf(name.replace('charts/', 'charts/_rels/').concat('.rels'));
      const id = attribute(xml, 'c:userShapes', 'r:id');
      if (!id) return undefined;
      const [rel] = new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(rels);
      expect(rel).to.include('relationships/chartUserShapes"');
      const target = path.posix.join('xl/charts', attribute(rel, 'Relationship', 'Target'));
      expect(types).to.match(new RegExp(`PartName="/${target}"[^>]*drawingml\\.chartshapes\\+xml"`));
      expect(xml).to.match(/<c:userShapes [^>]*\/><\/c:chartSpace>$/);
      return {zip, xml: await textOf(target), rels: await textOf(target.replace('drawings/', 'drawings/_rels/').concat('.rels'))};
    })
  );
};
const anchorsOf = xml => xml.match(/<cdr:(?:rel|abs)SizeAnchor>[^]*?<\/cdr:(?:rel|abs)SizeAnchor>/g) || [];
const namesOf = xml => (xml.match(/<cdr:cNvPr [^>]*/g) || []).map(text => / name="([^"]*)"/.exec(text)[1]);
// where a part of a chart of so many points is, as Excel 2007 says it
const inside = (part, points) => Math.round(((part * (points - 8) + 4) / points) * 1e5) / 1e5;
const placeOf = xml => (xml.match(/<cdr:[xy]>[\d.]+/g) || []).map(text => Number(text.slice(7)));

const wide = text => Buffer.from(`${text}\0`, 'utf16le');
// 1/4000 of the size of the chart, as two numbers of 16 bits
const at = (...numbers) => [0, ...numbers.flatMap(number => [number & 0xffff, (number >> 16) & 0xffff])];
const box = (name, more = {}) => ({type: 1, anchor: at(400, 800, 1200, 2000), object: X.object(2, 1), ...more, props: [[896, wide(name)], ...(more.props || [])]});

const chartWith = (shapes, rules) => C.chart({groups: [BAR], after: [X.drawing(shapes, rules)]});
const save = async (shapes, {rules, globals = [], records = []} = {}) => {
  const list = [X.font('Arial'), X.xf(), ...globals, ...C.LINKS];
  const workbook = await load(X.file([X.drawing([C.shape(chartWith(shapes, rules)), ...records])], {globals: list}));
  const saved = await workbook.xlsx.writeBuffer();
  const [drawn] = await drawnOf(saved);
  return {workbook, saved, ...(drawn || {xml: ''}), warnings: warningsOf(workbook)};
};

(engine && engine.name === 'rust' ? describe : describe.skip)('the shapes in a chart of an .xls', () => {
  describe('from an .xlsx, by LibreOffice', () => {
    let original;
    let saved;
    let workbook;

    before(async () => {
      workbook = await load(read('chart-shapes.xls'));
      [saved] = await drawnOf(await workbook.xlsx.writeBuffer());
      const zip = await JSZip.loadAsync(read('chart-shapes.xlsx'));
      original = await zip.files['xl/drawings/drawing9.xml'].async('string');
    });

    it('are all there, in the same order, with the group and what is in it', () => {
      expect(workbook.warnings).to.deep.equal([]);
      expect(namesOf(original)).to.have.length(9);
      expect(namesOf(saved.xml)).to.deep.equal(namesOf(original));
      expect(saved.xml).to.match(/<cdr:grpSp>[^]*"In group"[^]*"Also in group"[^]*<\/cdr:grpSp>/);
      expect(saved.xml).not.to.include('xdr:');
    });

    it('have the same place and size, but for the border of the chart', () => {
      const [ours, theirs] = [saved.xml, original].map(anchorsOf);
      expect(ours).to.have.length(theirs.length);
      theirs.forEach((anchor, i) => {
        // LibreOffice moves one that is turned
        if (/ rot="/.test(anchor)) return;
        placeOf(anchor).forEach((place, k) => expect(placeOf(ours[i])[k], anchor).to.be.closeTo(place, 0.02));
      });
    });

    it('have the same text, colors, line and picture', () => {
      const colorsOf = xml => anchorsOf(xml).map(anchor => anchor.match(/srgbClr val="\w+"/g));
      expect(colorsOf(saved.xml)).to.deep.equal(colorsOf(original));
      const textOf = xml => (xml.match(/<a:t>[^<]*/g) || []).concat(['sz', 'b'].map(name => attribute(xml, 'a:rPr', name)));
      expect(textOf(saved.xml)).to.deep.equal(textOf(original));
      expect(saved.xml).to.include('<a:prstDash val="dash"/>');
      expect(saved.xml).to.include('rot="1800000"');
      const Id = attribute(saved.xml, 'a:blip', 'r:embed');
      const target = path.posix.join('xl/drawings', attribute(saved.rels, 'Relationship', 'Target'));
      expect(attribute(saved.rels, 'Relationship', 'Id')).to.equal(Id);
      expect(saved.zip.files).to.have.property(target);
    });

    it('are the same after the file is read, changed and saved again', async () => {
      const again = await load(await workbook.xlsx.writeBuffer());
      again.worksheets[0].spliceRows(1, 0, ['new']);
      again.worksheets[0].name = 'Other';
      const [other] = await drawnOf(await again.xlsx.writeBuffer());
      expect(again.warnings).to.deep.equal([]);
      expect(other.xml).to.equal(saved.xml);
    });
  });

  it('grow with the chart or do not, and are in its box', async () => {
    const {xml, warnings} = await save([
      box('Grows'),
      box('Fixed', {anchor: [2, ...at(400, 800, 1200, 2000).slice(1)]}),
      // what is out of the border
      box('Edge', {anchor: at(-40, -40, 4040, 4050)}),
      box('Backwards', {anchor: at(1200, 2000, 400, 800)}),
    ]);
    expect(warnings).to.deep.equal([]);
    const [grows, fixed, edge, backwards] = anchorsOf(xml);
    // 400 by 300 points
    const place = [inside(0.1, 400), inside(0.2, 300), inside(0.3, 400), inside(0.5, 300)];
    expect(placeOf(grows)).to.deep.equal(place);
    expect(grows).to.include('<a:off x="548640" y="792480"/><a:ext cx="995680" cy="1112520"/>');
    expect(fixed).to.match(/^<cdr:absSizeAnchor><cdr:from><cdr:x>0\.108<\/cdr:x><cdr:y>0\.208<\/cdr:y><\/cdr:from><cdr:ext cx="995680" cy="1112520"\/><cdr:sp /);
    placeOf(edge).forEach((one, i) => expect(one).to.be.closeTo([0, 0, 1, 1][i], 0.015));
    expect(placeOf(backwards)).to.deep.equal(place);
  });

  it('are where Excel 2007 has them', async () => {
    // from a file of Excel: the height of the chart, the place of the old records, and that of the new ones
    const known = [
      [3705225, [3793, 4003], [0.936, 0.98715]],
      [3705225, [3787, 3997], [0.93453, 0.98569]],
      [3762375, [3802, 3956], [0.93836, 0.97589]],
      [3762375, [82, 181], [0.03361, 0.05774]],
    ];
    for (const [height, [top, bottom], places] of known) {
      const shapes = [box('It', {anchor: at(400, top, 800, bottom)})];
      const records = C.chart({groups: [BAR], size: [400, height / 12700], after: [X.drawing(shapes)]});
      // eslint-disable-next-line no-await-in-loop
      const workbook = await load(X.file([X.drawing([C.shape(records)])], {globals: [X.font('Arial'), X.xf(), ...C.LINKS]}));
      // eslint-disable-next-line no-await-in-loop
      const [{xml}] = await drawnOf(await workbook.xlsx.writeBuffer());
      expect(workbook.warnings).to.deep.equal([]);
      const [, y1, , y2] = placeOf(xml);
      expect(y1).to.be.closeTo(places[0], 0.0003);
      expect(y2).to.be.closeTo(places[1], 0.0003);
    }
  });

  it('have lines that hold on to them, and a text that looks like XML', async () => {
    const line = {type: 32, anchor: at(1200, 1000, 2000, 1000), props: [[896, wide('Line')]], object: X.object(1, 3)};
    const text = X.boxText('a < b & <xdr:c>');
    const shapes = [box('One', {text}), box('Two', {anchor: at(2000, 800, 2800, 2000), object: X.object(2, 2)}), line];
    const {xml, warnings} = await save(shapes, {rules: [{line: 1027, from: [1025, 3], to: [1026, 1]}]});
    expect(warnings).to.deep.equal([]);
    expect(xml).to.include('<a:t>a &lt; b &amp; &lt;xdr:c&gt;</a:t>');
    expect(xml).to.match(/<cdr:cxnSp macro=""><cdr:nvCxnSpPr><cdr:cNvPr id="1027" name="Line"\/><cdr:cNvCxnSpPr><a:stCxn id="1025" idx="3"\/><a:endCxn id="1026" idx="1"\/>/);
  });

  it('have a macro, a link and the cell of a text, that follows its sheet', async () => {
    const formula = (...tokens) => cat(u16(tokens.length), u32(0), u8(...tokens));
    const textOf = tokens => cat(record(0x1b6, u16(0x12, 0, 0, 0, 0, 0, 0, 0), u16(tokens.length), tokens));
    const names = [record(0x18, u16(0x0e), u8(0, 3), u16(0, 0, 0), u8(0, 0, 0, 0), X.characters('Run'))];
    const URL = Buffer.from('d0c9ea79f9bace118c8200aa004ba90b0200000003000000e0c9ea79f9bace118c8200aa004ba90b', 'hex');
    const target = wide('https://example.com/?a=1&b=2');
    const shapes = [
      box('With macro', {object: X.object(2, 1, {more: [u16(4, 12), formula(0x23, 1, 0, 0, 0), u8(0)]})}),
      box('With link', {props: [[898, cat(URL, u32(target.length), target)]], object: X.object(2, 2)}),
      box('With cell', {text: textOf(formula(0x3a, 0, 0, 4, 0, 1, 0)), object: X.object(2, 3)}),
      // a cell that does not say its sheet
      box('With own cell', {text: textOf(formula(0x24, 4, 0, 1, 0)), object: X.object(2, 4)}),
    ];
    const globals = [X.font('Arial'), X.xf(), ...C.LINKS];
    const workbook = await load(X.file([X.drawing([C.shape(chartWith(shapes))])], {globals, after: names}));
    expect(warningsOf(workbook).filter(([name]) => name === 'shapeParts')).to.deep.equal([]);
    const [{xml, rels}] = await drawnOf(await workbook.xlsx.writeBuffer());
    expect(xml).to.include('<cdr:sp macro="[0]!Run" textlink="">');
    expect(rels).to.include('Target="https://example.com/?a=1&amp;b=2" TargetMode="External"');
    const linksOf = text => (text.match(/textlink="[^"]+"/g) || []).map(link => link.slice(10, -1).replace(/&apos;/g, "'"));
    expect(linksOf(xml)).to.deep.equal(['Sheet1!$B$5', "'Sheet1'!$B$5"]);
    const again = await load(await workbook.xlsx.writeBuffer());
    again.worksheets[0].getCell('B5').value = 'It';
    again.worksheets[0].name = 'New name';
    again.worksheets[0].spliceRows(1, 0, ['new']);
    const [other] = await drawnOf(await again.xlsx.writeBuffer());
    expect(linksOf(other.xml)).to.deep.equal(["'New name'!$B$6", "'New name'!$B$6"]);
  });

  it('have the forms of Excel 97, with their handles and turn', async () => {
    const {xml, warnings} = await save([
      box('Star', {type: 12}),
      box('Arrow', {type: 13, object: X.object(2, 2), props: [[327, 10800]]}),
      box('Turned', {type: 3, object: X.object(3, 3), props: [[4, 90 * 65536]]}),
    ]);
    expect(warnings).to.deep.equal([]);
    const [star, arrow, turned] = anchorsOf(xml);
    expect(star).to.include('prst="star5"');
    // 1112520 high, 995680 wide
    expect(arrow).to.match(/prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 50000"\/><a:gd name="adj2" fmla="val 50000"\/>/);
    expect(turned).to.include('<a:xfrm rot="5400000"><a:off x="490220" y="850900"/><a:ext cx="1112520" cy="995680"/>');
  });

  it('may be WordArt', async () => {
    const {xml, warnings} = await save([box('Words', {type: 156, props: [[192, wide('Big')]]})]);
    expect(warnings).to.deep.equal([]);
    expect(xml).to.match(/<cdr:txBody>[^]*prst="textWave1"[^]*<a:t>Big<\/a:t>[^]*<\/cdr:txBody>/);
  });

  it('look as Excel 2007 says', async () => {
    const zip = new JSZip();
    const rel = '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/shapeXml" Target="drs/shapexml.xml"/>';
    zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`);
    const corner = tag => `<cdr:${tag}><cdr:x>0.9</cdr:x><cdr:y>0.9</cdr:y></cdr:${tag}>`;
    const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const glow = '<a:effectLst><a:glow rad="63500"><a:schemeClr val="accent2"/></a:glow></a:effectLst>';
    const xmlOf = root =>
      `<c:${root} xmlns:c="${CHART}"><cdr:relSizeAnchor xmlns:cdr="${CHART}Drawing">${corner('from')}${corner('to')}<cdr:sp xmlns:a="${MAIN}"><cdr:nvSpPr><cdr:cNvPr id="9" name="Inside"/><cdr:cNvSpPr/></cdr:nvSpPr>` +
      `<cdr:spPr><a:xfrm><a:off x="5" y="6"/><a:ext cx="7" cy="8"/></a:xfrm><a:prstGeom prst="heart"><a:avLst/></a:prstGeom>${glow}</cdr:spPr></cdr:sp></cdr:relSizeAnchor></c:${root}>`;
    const pack = async root => {
      zip.file('drs/shapexml.xml', xmlOf(root));
      return zip.generateAsync({type: 'nodebuffer'});
    };
    const {xml, warnings} = await save([box('It', {props: [[PACKAGE, await pack('anchor')]]})]);
    expect(warnings).to.deep.equal([]);
    expect(xml).to.include(`<a:prstGeom prst="heart"><a:avLst/></a:prstGeom>${glow}</cdr:spPr>`);
    expect(xml).to.include('name="It"');
    // the place is that of the old records
    expect(placeOf(xml)[0]).to.equal(inside(0.1, 400));
    const other = await save([box('It', {props: [[PACKAGE, await pack('chart')]]})]);
    expect(other.warnings).to.deep.equal([['shapeParts', 1]]);
    expect(other.xml).to.include('prst="rect"');
  });

  it('are in a sheet that is only a chart, and each chart has its own', async () => {
    const sheets = ['A', 'B', 'C'].map((name, i) => ({name, kind: 2, bof: 0x20, records: i < 2 ? chartWith([box(`In ${name}`)]) : C.chart({groups: [BAR]})}));
    const pixel = Buffer.concat([Buffer.alloc(17), Buffer.from('89504e470d0a1a0a', 'hex')]);
    const pictures = X.pictures([{kind: 0xf01e, instance: 0x6e0, data: pixel}]);
    sheets[1].records = chartWith([box('In B', {type: 75, props: [[260, 1]], object: X.object(8, 1)})]);
    const cells = {name: 'Cells', records: [X.drawing([C.shape(chartWith([box('In a sheet')])), box('Not in a chart', {anchor: [0, 10, 0, 2, 0, 12, 0, 6, 0]})])]};
    const workbook = await load(X.container({Workbook: X.stream({globals: [X.font('Arial'), X.xf(), ...C.LINKS, pictures], sheets: [cells, ...sheets]})}));
    expect(workbook.warnings).to.deep.equal([]);
    const saved = await workbook.xlsx.writeBuffer();
    const drawn = await drawnOf(saved);
    expect(drawn.map(one => (one ? namesOf(one.xml).join() : '')).sort()).to.deep.equal(['', 'In A', 'In B', 'In a sheet']);
    const picture = drawn.find(one => one && one.xml.includes('<cdr:pic>'));
    const zip = await JSZip.loadAsync(saved);
    expect(zip.files).to.have.property(path.posix.join('xl/drawings', attribute(picture.rels, 'Relationship', 'Target')));
    expect(await zip.files['xl/drawings/drawing1.xml'].async('string')).to.include('name="Not in a chart"');
    expect((await load(saved)).warnings).to.deep.equal([]);
  });

  it('are in the warnings if an .xlsx has no place for them', async () => {
    const {xml, warnings} = await save([
      box('Good'),
      box('Button', {object: X.object(7, 2)}),
      box('Chart', {object: X.object(5, 3)}),
      box('Out', {anchor: at(-2000, 0, 1000, 1000), object: X.object(2, 4)}),
      box('No place', {anchor: [0, 1], object: X.object(2, 5)}),
      // the arrow of a list is not one
      box('Arrow', {object: X.object(20, 6, {flags: 0x100})}),
    ]);
    expect(namesOf(xml)).to.deep.equal(['Good', 'Out']);
    expect(warnings.sort()).to.deep.equal([['charts', 1], ['formControls', 1], ['shapeParts', 1], ['shapes', 1]]);
    // none of them is there, so there is no part for them
    const nothing = await save([box('Button', {object: X.object(7, 1)})]);
    expect(nothing.xml).to.equal('');
    expect(nothing.warnings).to.deep.equal([['formControls', 1]]);
  });

  it('give a warning if they were not locked or not printed', async () => {
    const flags = {locked: 1, printed: 16};
    const {xml, warnings} = await save([
      box('Usual'),
      box('Free', {object: X.object(2, 2, {flags: flags.printed})}),
      box('Not on paper', {object: X.object(2, 3, {flags: flags.locked})}),
      {...box('Group'), object: X.object(0, 4), box: [0, 0, 10, 10], children: [box('Free too', {anchor: undefined, child: [0, 0, 5, 5], object: X.object(2, 5, {flags: 0})})]},
    ]);
    expect(namesOf(xml)).to.deep.equal(['Usual', 'Free', 'Not on paper', 'Group', 'Free too']);
    expect(warnings).to.deep.equal([['shapeLocks', 3]]);
  });

  it('that are damaged do not stop the rest of the file', async () => {
    const text = X.boxText('A text');
    const cut = Buffer.concat([X.record(0x1b6, u16(0x212, 0, 0, 0, 0, 90, 16), u16(0, 0)), X.record(0x3c, X.characters('A'))]);
    const {xml, warnings, workbook} = await save([box('One', {text: cut}), box('Two', {text, object: X.object(2, 2)})]);
    expect(warnings).to.deep.equal([['shapeParts', 1]]);
    expect(workbook.worksheets).to.have.length(1);
    expect(namesOf(xml)).to.deep.equal(['One', 'Two']);
    expect(xml.match(/<a:t>[^<]*/g)).to.deep.equal(['<a:t>A text']);
    const object = await save([box('One', {object: X.record(0x5d, u16(0x15, 18, 2))}), box('Two', {object: X.object(2, 2)})]);
    expect(object.warnings).to.deep.equal([['shapeParts', 1]]);
    expect(namesOf(object.xml)).to.deep.equal(['One', 'Two']);
  });

  it('are an .xlsx if the chart has no size or one that is damaged', async () => {
    for (const size of [[0, 0], [1, 300], [NaN, 5]]) {
      const child = {...box('In', {anchor: undefined, child: [0, 0, 50, 100], flags: 0xa02, object: X.object(2, 3)})};
      const group = {children: [child], box: [0, 0, 100, 100], anchor: at(0, 0, 0x7fffffff, 2000), object: X.object(0, 2)};
      const records = C.chart({groups: [BAR], size, after: [X.drawing([box('It'), group])]});
      // eslint-disable-next-line no-await-in-loop
      const workbook = await load(X.file([X.drawing([C.shape(records)])], {globals: [X.font('Arial'), X.xf(), ...C.LINKS]}));
      // eslint-disable-next-line no-await-in-loop
      const [{xml}] = await drawnOf(await workbook.xlsx.writeBuffer());
      expect(namesOf(xml)).to.deep.equal(['It', 'Group 2', 'In']);
      expect(xml).not.to.match(/NaN|Infinity|undefined/);
      placeOf(xml).forEach(place => expect(place).to.be.within(0, 1));
    }
  });
});
