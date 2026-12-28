// Charts, shapes, chart sheets and links to other workbooks: oxcel does not model them, and they must
// be there after load, a change and write.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const Original = require('exceljs-original');
const x = require('./package');

const ExcelJS = verquire('exceljs');

const {anchor, build, chart, chartEx, chartExFrame, chartFrame, check, connector, drawing} = x;
const {group, picture, rels, shape, types, PNG} = x;

const PNG2 = Buffer.concat([PNG, Buffer.from('2')]);
const PNG3 = Buffer.concat([PNG, Buffer.from('3')]);

const load = async (buffer, options) => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer, options);
  return wb;
};
const write = async (wb, options) => check(await wb.xlsx.writeBuffer(options));

const count = (text, pattern) => (text.match(new RegExp(pattern, 'g')) || []).length;

// a sheet with one chart
const simple = (options = {}) =>
  build({
    sheets: [{name: 'Data'}, {name: 'Report', drawing: '../drawings/drawing1.xml'}],
    ...options,
    parts: {
      'xl/drawings/drawing1.xml': [drawing(anchor([3, 1], chartFrame(2, 'rId1'))), types.drawing],
      'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['chart', '../charts/chart1.xml']}),
      'xl/charts/chart1.xml': [chart(), types.chart],
      ...options.parts,
    },
  });

// all that Excel can put in a drawing and in a chart
const full = () =>
  build({
    sheets: [{name: 'Data'}, {name: 'Report', drawing: '../drawings/drawing1.xml'}],
    parts: {
      'xl/drawings/drawing1.xml': [
        drawing(
          [
            anchor([3, 1], picture(2, 'rId7')),
            anchor([3, 4], chartFrame(3, 'rId1')),
            anchor([9, 4], chartExFrame(4, 'rId3')),
            anchor([3, 20], shape(5, 'Box', 'A box &amp; é 😀')),
            anchor([3, 22], connector(6)),
            anchor([3, 24], group(7, picture(8, 'rId4') + shape(9, 'In group', 'x'))),
            anchor([9, 24], picture(10, 'rId7')),
          ].join('\n<!-- <xdr:twoCellAnchor> -->')
        ),
        types.drawing,
      ],
      'xl/drawings/_rels/drawing1.xml.rels': rels({
        rId1: ['chart', '../charts/chart1.xml'],
        rId3: ['chartEx', '/xl/charts/chartEx1.xml'],
        rId4: ['image', '../media/image2.png'],
        rId7: ['image', '../media/image1.png'],
      }),
      'xl/charts/chart1.xml': [
        chart({
          inner: {
            after: '<c:externalData r:id="rId3"><c:autoUpdate val="0"/></c:externalData><c:userShapes r:id="rId5"/>',
          },
        }),
        types.chart,
      ],
      'xl/charts/_rels/chart1.xml.rels': rels({
        rId1: ['style', 'style1.xml'],
        rId2: ['colors', 'colors1.xml'],
        rId3: ['package', '../embeddings/Microsoft_Excel_Worksheet.xlsx'],
        rId4: ['image', '../media/image3.png'],
        rId5: ['chartShapes', '../drawings/drawing2.xml'],
        rId6: ['themeOverride', '../theme/themeOverride1.xml'],
        rId8: ['image', 'https://example.com/a.png', 'External'],
      }),
      'xl/charts/style1.xml': ['<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="201"/>', types.style],
      'xl/charts/colors1.xml': ['<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" meth="cycle" id="10"/>', types.colors],
      'xl/charts/chartEx1.xml': [chartEx(), types.chartEx],
      'xl/drawings/drawing2.xml': [
        '<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:x r:id="rId1"/></c:userShapes>',
        types.chartShapes,
      ],
      'xl/drawings/_rels/drawing2.xml.rels': rels({rId1: ['image', '../media/image3.png']}),
      'xl/theme/themeOverride1.xml': ['<a:themeOverride xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>', types.themeOverride],
      'xl/embeddings/Microsoft_Excel_Worksheet.xlsx': [Buffer.from('PK a workbook \0\xff', 'latin1'), types.package],
      'xl/media/image1.png': PNG,
      'xl/media/image2.png': PNG2,
      'xl/media/image3.png': PNG3,
    },
  });

describe('charts and shapes of a file', function() {
  this.timeout(20000);

  it('are there after a change', async () => {
    const buffer = await simple();
    const wb = await load(buffer);
    wb.getWorksheet('Data').getCell('B2').value = 99;
    const file = await write(wb);
    const [name] = file.follow(file.drawingOf('Report'), 'chart');
    expect(file.text(name)).to.equal(chart());
    expect(file.typeOf(name)).to.equal(types.chart);
    expect(file.text('xl/worksheets/sheet1.xml')).to.include('<v>99</v>');
    expect(file.text(file.drawingOf('Report'))).to.include(anchor([3, 1], chartFrame(2, 'rId1')));
  });

  it('keep all their parts, byte by byte', async () => {
    const before = await check(await full());
    const file = await write(await load(await full()));
    const from = file.drawingOf('Report');
    const [chartName] = file.follow(from, 'chart');
    const same = (name, original) => expect(file.parts[name].equals(before.parts[original]), name).to.equal(true);
    same(chartName, 'xl/charts/chart1.xml');
    same(file.follow(from, 'chartEx')[0], 'xl/charts/chartEx1.xml');
    ['style', 'colors', 'package', 'chartShapes', 'themeOverride'].forEach(type => {
      const [name] = file.follow(chartName, type);
      const [original] = before.follow('xl/charts/chart1.xml', type);
      same(name, original);
      expect(file.typeOf(name)).to.equal(before.typeOf(original));
    });
    const image = file.follow(chartName, 'image');
    expect(file.parts[image[0]].equals(PNG3)).to.equal(true);
    expect(image[1]).to.equal('https://example.com/a.png');
    expect(file.rels[chartName].rId8.TargetMode).to.equal('External');
    const [shapes] = file.follow(chartName, 'chartShapes');
    expect(file.parts[file.follow(shapes, 'image')[0]].equals(PNG3)).to.equal(true);
    // each picture once: those of the API and those of the charts are the same
    expect(file.names.filter(name => name.startsWith('xl/media/'))).to.have.length(3);
  });

  it('keep their order, with the pictures of the API among them', async () => {
    const wb = await load(await full());
    const ws = wb.getWorksheet('Report');
    // the picture of the group is one that ExcelJS gives too
    expect(ws.getImages().map(({imageId}) => wb.getImage(imageId).name)).to.deep.equal(['image1', 'image2', 'image1']);
    ws.addImage(wb.addImage({buffer: PNG, extension: 'png'}), 'A10:B12');
    const file = await write(wb);
    const name = file.drawingOf('Report');
    const text = file.text(name);
    const shapes = text.match(/<xdr:twoCellAnchor[^]*?<\/xdr:twoCellAnchor>/g).map(xml =>
      /<xdr:(grpSp|cxnSp|sp|graphicFrame|pic)\b/.exec(xml.replace(/<mc:Fallback>[^]*<\/mc:Fallback>/, ''))[1]
    );
    expect(shapes).to.deep.equal(['pic', 'graphicFrame', 'graphicFrame', 'sp', 'cxnSp', 'grpSp', 'pic', 'pic']);
    expect(text).to.include('A box &amp; é 😀');
    const inGroup = /<xdr:grpSp>[^]*?r:embed="(\w+)"/.exec(text)[1];
    expect(file.parts[file.rels[name][inGroup].part].equals(PNG2)).to.equal(true);
    const ids = [...text.matchAll(/r:embed="(\w+)"/g)].map(match => file.parts[file.rels[name][match[1]].part]);
    expect(ids.map(data => data.length)).to.deep.equal([PNG, PNG2, PNG, PNG].map(data => data.length));
  });

  it('keep a picture that shows cells, also without other shapes', async () => {
    const ext =
      '<a:extLst><a:ext uri="{84589F7E-364E-4C9E-8A38-B11213B215E9}"><a14:cameraTool ' +
      'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" cellRange="$A$1:$B$2"/></a:ext></a:extLst>';
    const camera = picture(2, 'rId1').replace(/<xdr:cNvPicPr\/>|<xdr:cNvPicPr>.*?<\/xdr:cNvPicPr>/, `<xdr:cNvPicPr>${ext}</xdr:cNvPicPr>`);
    expect(camera).to.include('cameraTool');
    const file = await build({
      sheets: [{name: 'Data', drawing: '../drawings/drawing1.xml'}],
      parts: {
        'xl/drawings/drawing1.xml': [drawing(anchor([3, 1], camera) + anchor([3, 9], picture(3, 'rId1'))), types.drawing],
        'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['image', '../media/image1.png']}),
        'xl/media/image1.png': [PNG],
      },
    });
    const wb = await load(file);
    expect(wb.worksheets[0].getImages()).to.have.length(2);
    const {text} = await write(wb);
    const after = await text('xl/drawings/drawing1.xml');
    expect(after).to.include(ext);
    expect(count(after, '<xdr:pic[ >]')).to.equal(2);
  });

  it('do not give a picture the place of another', async () => {
    const parts = {
      'xl/drawings/drawing1.xml': [
        drawing(
          anchor([3, 1], picture(2, 'rId2')) +
            anchor([3, 5], picture(3, 'rId1')) +
            anchor([3, 9], group(4, picture(5, 'rId3'))) +
            anchor([3, 13], picture(6, 'rId1'))
        ),
        types.drawing,
      ],
      'xl/drawings/_rels/drawing1.xml.rels': rels({
        rId1: ['image', '../media/image1.png'],
        rId2: ['image', '../media/image2.png'],
        rId3: ['image', '../media/image3.png'],
      }),
      'xl/media/image1.png': PNG,
      'xl/media/image2.png': PNG2,
      'xl/media/image3.png': PNG3,
    };
    const file = await write(await load(await simple({parts})));
    const name = file.drawingOf('Report');
    const pictures = [...file.text(name).matchAll(/r:embed="(\w+)"/g)].map(match => file.parts[file.rels[name][match[1]].part]);
    expect(pictures.map(data => data.toString('hex'))).to.deep.equal([PNG2, PNG, PNG3, PNG].map(data => data.toString('hex')));
  });

  it('give the same file when they are written again', async () => {
    // a picture has another one in each file
    const withoutIds = text => text.replace(/(<a16:creationId [^>]*id=")[^"]*/g, '$1');
    const wb = await load(await full());
    const first = await write(wb);
    const second = await write(wb);
    const third = await write(await load(await wb.xlsx.writeBuffer()));
    [second, third].forEach(file => {
      expect(file.names).to.deep.equal(first.names);
      file.names
        .filter(name => !name.startsWith('docProps/'))
        .forEach(name => expect(withoutIds(file.text(name)), name).to.equal(withoutIds(first.text(name))));
    });
  });

  it('are kept from a drawing with other prefixes', async () => {
    const xml = drawing(anchor([3, 1], chartFrame(2, 'rId1')) + anchor([9, 1], picture(3, 'rId2')))
      .replace('xmlns:xdr=', 'xmlns=')
      .replace('xmlns:a=', 'xmlns:q=')
      .replace(/(<\/?)xdr:/g, '$1')
      .replace(/(<\/?)a:/g, '$1q:');
    const wb = await load(
      await simple({
        sheets: [{name: 'Data'}, {name: 'Report', drawing: '/xl/drawings/drawing1.xml'}],
        parts: {
          'xl/drawings/drawing1.xml': [xml, types.drawing],
          'xl/drawings/_rels/drawing1.xml.rels': rels({
            rId1: ['chart', '/xl/charts/chart1.xml'],
            rId2: ['image', '/xl/media/image1.png'],
          }),
          'xl/media/image1.png': PNG,
        },
      })
    );
    wb.getWorksheet('Report').addImage(wb.addImage({buffer: PNG2, extension: 'png'}), 'A10:B12');
    const file = await write(wb);
    const name = file.drawingOf('Report');
    expect(file.follow(name, 'chart')).to.have.length(1);
    expect(file.follow(name, 'image').map(image => file.parts[image].length)).to.have.members([PNG.length, PNG2.length]);
  });

  it('are kept from a drawing that names everything at its start, as openpyxl does', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const xml = drawing(anchor([3, 1], chartFrame(2, 'rId1')))
      .replace(/ xmlns:[cr]="[^"]*"/g, '')
      .replace('xmlns:xdr=', `xmlns:c="${CHART}" xmlns:r="${REL}" xmlns=`)
      .replace(/(<\/?)xdr:/g, '$1');
    const file = await write(await load(await simple({parts: {'xl/drawings/drawing1.xml': [xml, types.drawing]}})));
    expect(file.follow(file.drawingOf('Report'), 'chart')).to.have.length(1);
  });

  it('do not go to another place when names collide', async () => {
    // the drawing of the second sheet of a file gets the name of the shapes of the chart
    const buffer = await full();
    const wb = await load(buffer);
    wb.getWorksheet('Data').addImage(wb.addImage({buffer: PNG, extension: 'png'}), 'D1:E2');
    const third = wb.addWorksheet('Third');
    third.addImage(0, 'D1:E2');
    const file = await write(wb);
    expect(new Set(['Data', 'Report', 'Third'].map(file.drawingOf)).size).to.equal(3);
    const [chartName] = file.follow(file.drawingOf('Report'), 'chart');
    const [shapes] = file.follow(chartName, 'chartShapes');
    expect(file.text(shapes)).to.include('userShapes');
  });

  it('live with links, notes, tables, a background and a pivot table', async () => {
    const wb = await load(await full());
    const ws = wb.getWorksheet('Report');
    ws.getCell('A9').value = {text: 'link', hyperlink: 'https://example.com'};
    ws.getCell('A10').note = 'a note';
    ws.addTable({name: 'T', ref: 'P1', headerRow: true, columns: [{name: 'x'}], rows: [[1], [2]]});
    ws.addBackgroundImage(0);
    const {warn} = console;
    console.warn = () => {};
    try {
      const source = wb.addWorksheet('Source');
      source.addRows([['A', 'B', 'C'], ['a', 'b', 1], ['c', 'd', 2]]);
      ws.addPivotTable({sourceSheet: source, rows: ['A'], columns: ['B'], values: ['C'], metric: 'sum'});
    } finally {
      console.warn = warn;
    }
    const file = await write(wb);
    expect(file.names).to.include('xl/pivotTables/pivotTable1.xml');
    expect(file.follow(file.drawingOf('Report'), 'chart')).to.have.length(1);
  });

  it('are not read when the user ignores the drawings', async () => {
    const file = await write(await load(await full(), {ignoreNodes: ['drawing']}));
    expect(file.names.filter(name => /charts|embeddings|drawings/.test(name))).to.deep.equal([]);
  });

  it('do not show in the model of a file without them', async () => {
    const wb = await load(await build({sheets: [{name: 'Data'}]}));
    expect(wb.model).not.to.have.property('preserved');
    expect(wb.worksheets[0].model).not.to.have.property('preserved');
  });

  it('of a pivot chart become a normal chart if the pivot table is not there', async () => {
    const inner = {before: '<c:pivotSource><c:name>[a.xlsx]Data!PivotTable1</c:name><c:fmtId val="0"/></c:pivotSource>'};
    const file = await write(await load(await simple({parts: {'xl/charts/chart1.xml': [chart({inner}), types.chart]}})));
    expect(file.text(file.follow(file.drawingOf('Report'), 'chart')[0])).to.equal(chart());
  });

  it('keep a SmartArt with the picture that its data points to', async () => {
    const diagram = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
    const kinds = ['Data', 'Layout', 'QuickStyle', 'Colors'];
    const type = kind => `application/vnd.openxmlformats-officedocument.drawingml.diagram${kind}+xml`;
    const parts = {
      'xl/drawings/drawing1.xml': [
        drawing(anchor([3, 1], x.frame(2, 'Diagram', diagram, `<dgm:relIds xmlns:dgm="${diagram}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:dm="rId1" r:lo="rId2" r:qs="rId3" r:cs="rId4"/>`))),
        types.drawing,
      ],
      'xl/drawings/_rels/drawing1.xml.rels': rels({
        ...Object.assign({}, ...kinds.map((kind, i) => ({[`rId${i + 1}`]: [`http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagram${kind}`, `../diagrams/${kind}1.xml`]}))),
        rId5: ['http://schemas.microsoft.com/office/2007/relationships/diagramDrawing', '../diagrams/drawing1.xml'],
      }),
      'xl/diagrams/drawing1.xml': ['<a/>', 'application/vnd.ms-office.drawingml.diagramDrawing+xml'],
    };
    kinds.forEach(kind => (parts[`xl/diagrams/${kind}1.xml`] = [`<${kind}/>`, type(kind)]));
    const wb = await load(await simple({parts}));
    wb.getWorksheet('Report').addImage(wb.addImage({buffer: PNG, extension: 'png'}), 'A10:B12');
    const file = await write(wb);
    const from = file.rels[file.drawingOf('Report')];
    expect(file.names.filter(name => /diagrams/.test(name))).to.have.length(5);
    expect(from.rId5.part).to.equal('xl/diagrams/drawing1.xml');
  });

  it('that need a part that is lost are lost too', async () => {
    const slicer = 'http://schemas.microsoft.com/office/drawing/2010/slicer';
    const control = '<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="_x0000_s1025"/></a:ext></a:extLst>';
    const file = await write(
      await load(
        await simple({
          parts: {
            'xl/drawings/drawing1.xml': [
              drawing(
                anchor([3, 1], chartFrame(2, 'rId1')) +
                  anchor([9, 1], x.frame(3, 'Slicer', slicer, `<sle:slicer xmlns:sle="${slicer}" name="Slicer"/>`)) +
                  anchor([9, 5], shape(1025, 'Button 1', 'x', {more: control}))
              ),
              types.drawing,
            ],
          },
        })
      )
    );
    const text = file.text(file.drawingOf('Report'));
    expect(count(text, '<xdr:twoCellAnchor')).to.equal(1);
    expect(text).to.include('graphicFrame');
  });
});

describe('charts and changes of the sheets', function() {
  this.timeout(20000);
  const formulas = (file, sheet) =>
    [...file.text(file.follow(file.drawingOf(sheet), 'chart')[0]).matchAll(/<c:f>([^<]*)<\/c:f>/g)].map(match =>
      match[1].replace(/&apos;/g, "'")
    );

  it('go away with their sheet, with all their parts', async () => {
    const wb = await load(await full());
    wb.removeWorksheet('Report');
    const file = await write(wb);
    expect(file.names.filter(name => /charts|embeddings|drawings|themeOverride/.test(name))).to.deep.equal([]);
  });

  it('follow the new name of a sheet', async () => {
    const wb = await load(await simple());
    wb.getWorksheet('Data').name = "Ana's & co";
    const file = await write(wb);
    expect(formulas(file, 'Report')).to.deep.equal(["'Ana''s &amp; co'!$B$1", "'Ana''s &amp; co'!$A$2:$A$4", "'Ana''s &amp; co'!$B$2:$B$4"]);
    // the same workbook, with its first name
    wb.getWorksheet("Ana's & co").name = 'Data';
    expect(formulas(await write(wb), 'Report')[0]).to.equal('Data!$B$1');
  });

  it('follow two sheets that change names with each other', async () => {
    const wb = await load(await simple({parts: {'xl/charts/chart1.xml': [chart().replace('Data!$B$1', 'Report!$B$1'), types.chart]}}));
    const [a, b] = wb.worksheets;
    a.name = 'x';
    b.name = 'Data';
    a.name = 'Report';
    const file = await write(wb);
    expect(formulas(file, 'Data')).to.deep.equal(["'Data'!$B$1", "'Report'!$A$2:$A$4", "'Report'!$B$2:$B$4"]);
  });

  it('leave other references as they are', async () => {
    const list = ['[1]Data!$A$1', '[0]!Name', '#REF!', "'[a.xlsx]Data'!$A$1", '_xlchart.v1.0'];
    const xml = chart({inner: {after: list.map(f => `<c:f>${f}</c:f>`).join('')}});
    const wb = await load(await simple({parts: {'xl/charts/chart1.xml': [xml, types.chart]}}));
    wb.getWorksheet('Data').name = 'New';
    expect(formulas(await write(wb), 'Report').slice(3)).to.deep.equal(list);
  });

  it('say #REF! for a sheet that is gone, as Excel does', async () => {
    const wb = await load(await simple());
    wb.removeWorksheet('Data');
    expect(formulas(await write(wb), 'Report')).to.deep.equal(['#REF!', '#REF!', '#REF!']);
  });

  it('do not take a new sheet for one that is gone', async () => {
    const wb = await load(await simple());
    wb.removeWorksheet('Data');
    wb.addWorksheet('Other');
    expect(formulas(await write(wb), 'Report')).to.deep.equal(['#REF!', '#REF!', '#REF!']);
    wb.addWorksheet('Data');
    expect(formulas(await write(wb), 'Report')[0]).to.equal('Data!$B$1');
  });

  it('stay with their sheet when the order changes', async () => {
    const wb = await load(await simple());
    wb.getWorksheet('Data').orderNo = 9;
    const file = await write(wb);
    expect(file.sheets.map(({name}) => name)).to.deep.equal(['Report', 'Data']);
    expect(formulas(file, 'Report')[0]).to.equal('Data!$B$1');
  });

  it('are copied with the model of a sheet', async () => {
    const own = {'xl/charts/chart1.xml': [chart({sheet: 'Report'}), types.chart]};
    const wb = await load(await simple({parts: own}));
    wb.addWorksheet('Copy').model = {...wb.getWorksheet('Report').model, name: 'Copy'};
    const file = await write(wb);
    expect(file.drawingOf('Copy')).not.to.equal(file.drawingOf('Report'));
    // each has its chart, about its own cells
    expect(formulas(file, 'Report')[0]).to.equal('Report!$B$1');
    expect(formulas(file, 'Copy')[0]).to.equal("'Copy'!$B$1");
  });

  it('go to another workbook with its model', async () => {
    const wb = await load(await full());
    const first = await write(wb);
    const other = new ExcelJS.Workbook();
    other.model = wb.model;
    const file = await write(other);
    expect(file.names).to.deep.equal(first.names);
  });

  it('go to another workbook with the model of a sheet', async () => {
    const wb = await load(await full());
    const other = new ExcelJS.Workbook();
    other.addWorksheet('Data');
    const {media, ...model} = wb.getWorksheet('Report').model;
    other.addWorksheet('Report').model = {...model, media: []};
    const file = await write(other);
    const [chartName] = file.follow(file.drawingOf('Report'), 'chart');
    // the pictures of the chart come along
    expect(file.parts[file.follow(chartName, 'image')[0]].equals(PNG3)).to.equal(true);
    expect(formulas(file, 'Report')[0]).to.equal('Data!$B$1');
  });

  it('survive a model that was JSON', async () => {
    const wb = await load(await full());
    const other = new ExcelJS.Workbook();
    const model = JSON.parse(JSON.stringify(wb.model));
    ['created', 'modified'].forEach(key => (model[key] = model[key] && new Date(model[key])));
    model.media.forEach(medium => (medium.buffer = Buffer.from(medium.buffer.data)));
    other.model = model;
    const file = await write(other);
    expect(file.follow(file.drawingOf('Report'), 'chart')).to.have.length(1);
  });
});

describe('a file with bad parts', function() {
  this.timeout(20000);
  const noChart = async options => {
    const wb = await load(await simple(options));
    const file = await write(wb);
    expect(file.names.filter(name => /charts\//.test(name))).to.deep.equal([]);
    return file;
  };
  const link = (target, type = 'chart') => ({
    parts: {'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: [type, target]})},
  });

  it('loses the chart when its part is missing', () => noChart(link('../charts/none.xml')));
  it('loses the chart when a target leaves the package', () => noChart(link('../../../../../xl/charts/chart1.xml')));
  it('loses the chart when a target is a URL', () => noChart(link('file:///etc/passwd')));
  it('loses the chart when it has no content type that fits', () =>
    noChart({parts: {'xl/charts/chart1.xml': [chart(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml']}}));

  ['../workbook.xml', '../worksheets/sheet1.xml', '../../[Content_Types].xml', '../_rels/workbook.xml.rels'].forEach(target => {
    it(`does not take ${target} as a chart`, () => noChart(link(target)));
  });

  it('loses the chart when it needs a part that is missing', () =>
    noChart({
      parts: {
        'xl/charts/chart1.xml': [chart({inner: {after: '<c:externalData r:id="rId1"/>'}}), types.chart],
        'xl/charts/_rels/chart1.xml.rels': rels({rId1: ['package', '../embeddings/none.xlsx']}),
      },
    }));

  it('keeps the chart when nobody uses what is missing', async () => {
    const wb = await load(await simple({parts: {'xl/charts/_rels/chart1.xml.rels': rels({rId1: ['style', 'none.xml']})}}));
    const file = await write(wb);
    expect(file.follow(file.drawingOf('Report'), 'chart')).to.have.length(1);
  });

  it('loses parts that go in circles', () =>
    noChart({
      parts: {
        'xl/charts/chart1.xml': [chart({inner: {after: '<c:userShapes r:id="rId1"/>'}}), types.chart],
        'xl/charts/_rels/chart1.xml.rels': rels({rId1: ['chart', 'chart1.xml']}),
      },
    }));

  it('gets good names for parts with strange ones', async () => {
    const strange = {
      'xl/charts/../../x.xml': 'xl/charts/a b.xml',
      'xl/worksheets/chart.rels': 'xl/worksheets/chart.rels',
      'xl/worksheets/sheet3.xml.x': 'xl/worksheets/_rels/sheet3.xml',
    };
    for (const name of Object.values(strange)) {
      const wb = await load(
        await simple({
          parts: {
            [name]: [chart(), types.chart],
            'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['chart', `/${name}`]}),
          },
        })
      );
      wb.addWorksheet('Third');
      const file = await write(wb);
      const [part] = file.follow(file.drawingOf('Report'), 'chart');
      expect(part).to.match(/^xl\/[\w-]+\/[\w-]+\.(xml|bin)$/);
    }
  });

  it('cannot take the place of a part of oxcel', async () => {
    const wb = await load(
      await simple({
        parts: {
          'XL/Styles.xml': [chart(), types.chart],
          'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['chart', '/XL/Styles.xml']}),
        },
      })
    );
    const file = await write(wb);
    expect(file.text('xl/styles.xml')).to.include('styleSheet');
  });

  it('does not bring a macro into a .xlsx through a chart', () =>
    noChart({
      parts: {
        'xl/charts/chart1.xml': [chart({inner: {after: '<c:externalData r:id="rId1"/>'}}), types.chart],
        'xl/charts/_rels/chart1.xml.rels': rels({rId1: ['package', '../vbaProject.bin']}),
        'xl/vbaProject.bin': [Buffer.from('macro'), types.vba],
      },
    }));

  describe('made to take minutes', () => {
    const LONG = 100000;
    const slow = {
      'a source of a pivot table with no end': '<c:pivotSource>'.repeat(LONG),
      'a formula with a long word': `<c:f>${'a'.repeat(LONG)}</c:f>`,
      'a formula with many quotes': `<c:f>${"'".repeat(LONG)}</c:f>`,
    };
    Object.keys(slow).forEach(name =>
      it(`takes no time for ${name}`, async () => {
        const wb = await load(await simple({parts: {'xl/charts/chart1.xml': [slow[name], types.chart]}}));
        wb.getWorksheet('Data').name = 'Other';
        await wb.xlsx.writeBuffer();
      }).timeout(3000)
    );
    it('takes no time for many rels that go nowhere', async () => {
      const list = Object.fromEntries(Array.from({length: 5000}, (_, i) => [`rId${i}`, ['image', `../media/no${i}.png`]]));
      const parts = {
        'xl/charts/chart1.xml': [`<!--${'"'.repeat(5e6)}-->${chart()}`, types.chart],
        'xl/charts/_rels/chart1.xml.rels': rels(list),
      };
      const wb = await load(await simple({parts}));
      expect(wb.getWorksheet('Report').model.preserved.drawing.anchors).to.have.length(1);
    }).timeout(3000);
  });

  it('respects the limit of the size', async () => {
    const {OXCEL_MAX_UNPACKED_MB: old} = process.env;
    process.env.OXCEL_MAX_UNPACKED_MB = '1';
    try {
      const parts = {'xl/charts/chart1.xml': [chart({inner: {after: ' '.repeat(3e6)}}), types.chart]};
      const error = await load(await simple({parts})).then(() => null, e => e);
      expect(error && error.message).to.include('OXCEL_MAX_UNPACKED_MB');
    } finally {
      if (old === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
      else process.env.OXCEL_MAX_UNPACKED_MB = old;
    }
  });
});

describe('chart sheets and links to other workbooks', function() {
  this.timeout(20000);
  const chartParts = {
    'xl/drawings/drawing1.xml': [drawing(anchor([0, 0], chartFrame(2, 'rId1'))), types.drawing],
    'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['chart', '../charts/chart1.xml']}),
    'xl/charts/chart1.xml': [chart({sheet: 'B'}), types.chart],
  };
  const withChartsheet = workbook =>
    build({
      workbook,
      sheets: [{name: 'A'}, {name: 'Chart1', chartsheet: true, drawing: '../drawings/drawing1.xml'}, {name: 'B'}],
      parts: chartParts,
      names: '<definedName name="_xlnm.Print_Area" localSheetId="2">B!$A$1:$B$4</definedName>',
    });

  it('keeps a chart sheet in its place', async () => {
    const wb = await load(await withChartsheet());
    expect(wb.worksheets.map(({name}) => name)).to.deep.equal(['A', 'B']);
    expect(wb.getWorksheet('B').pageSetup.printArea).to.equal('A1:B4');
    expect(wb.getWorksheet('A').pageSetup.printArea).to.equal(undefined);
    wb.getWorksheet('B').name = 'C';
    wb.addWorksheet('D').addImage(wb.addImage({buffer: PNG, extension: 'png'}), 'A1:B2');
    const file = await write(wb);
    expect(file.sheets.map(({name}) => name)).to.deep.equal(['A', 'Chart1', 'C', 'D']);
    expect(file.text('xl/workbook.xml')).to.include('localSheetId="2"');
    const [name] = file.follow(file.drawingOf('Chart1'), 'chart');
    expect(file.text(name)).to.include('<c:f>&apos;C&apos;!$B$1</c:f>');
    const again = await load(await wb.xlsx.writeBuffer());
    expect(again.getWorksheet('C').pageSetup.printArea).to.equal('A1:B4');
  });

  it('finds another name for a chart sheet if a sheet has it', async () => {
    const wb = await load(await withChartsheet());
    wb.addWorksheet('chart1');
    wb.removeWorksheet('A');
    const file = await write(wb);
    expect(file.sheets.map(({name}) => name)).to.deep.equal(['Chart1 (2)', 'B', 'chart1']);
  });

  it('is still the first sheet of a view of the user if a new sheet takes its number', async () => {
    const guid = '{11111111-2222-3333-4444-55555555AAAA}';
    const view = `<customWorkbookView name="Mine" guid="${guid}" windowWidth="9" windowHeight="9" activeSheetId="2"/>`;
    const wb = await load(await withChartsheet(`<customWorkbookViews>${view}</customWorkbookViews>`));
    wb.addWorksheet('D');
    const file = await write(wb);
    const [, id] = /activeSheetId="(\d+)"/.exec(file.text('xl/workbook.xml'));
    expect(file.text('xl/workbook.xml')).to.match(new RegExp(`<sheet sheetId="${id}" name="Chart1"`));
  });

  it('keeps the chart sheet of a file of Excel', async () => {
    const buffer = fs.readFileSync(path.join(__dirname, '../integration/data/chart-sheet.xlsx'));
    const before = await check(buffer);
    const file = await write(await load(buffer));
    expect(file.sheets.map(({name}) => name)).to.deep.equal(before.sheets.map(({name}) => name));
    expect(file.names.filter(name => /chart/.test(name))).to.have.members(before.names.filter(name => /chart/.test(name)));
  });

  const linked = workbookRels =>
    build({
      sheets: [{name: 'A'}],
      workbookRels,
      workbook: '<externalReferences><externalReference r:id="rId8"/><externalReference r:id="rId7"/></externalReferences>',
      names: '<definedName name="n">A!$A$1</definedName>',
      parts: Object.assign(
        {},
        ...[1, 2].map(n => ({
          [`xl/externalLinks/externalLink${n}.xml`]: [
            `<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></externalLink>`,
            types.externalLink,
          ],
          [`xl/externalLinks/_rels/externalLink${n}.xml.rels`]: rels({rId1: ['externalPath', `book${n}.xlsx`, 'External']}),
        }))
      ),
    });

  it('keeps the links to other workbooks, in their order', async () => {
    const file = await write(
      await load(
        await linked({
          rId7: ['externalLink', 'externalLinks/externalLink1.xml'],
          rId8: ['externalLink', 'externalLinks/externalLink2.xml'],
        })
      )
    );
    const text = file.text('xl/workbook.xml');
    const targets = [...text.matchAll(/<externalReference r:id="(\w+)"/g)].map(([, id]) => {
      const rel = file.rels[file.rels['xl/workbook.xml'][id].part].rId1;
      return [rel.Target, rel.TargetMode];
    });
    expect(targets).to.deep.equal([['book2.xlsx', 'External'], ['book1.xlsx', 'External']]);
    expect(text).to.match(/<\/sheets><externalReferences>.*<\/externalReferences><definedNames>/);
  });

  it('keeps no link if one of them is broken, because the formulas count them', async () => {
    const file = await write(await load(await linked({rId7: ['externalLink', 'externalLinks/externalLink1.xml']})));
    expect(file.names.join()).not.to.include('externalLink');
  });
});

describe('what the original ExcelJS reads', function() {
  this.timeout(20000);
  it('reads the files with charts, with the pictures of the API', async () => {
    const buffer = await (await load(await full())).xlsx.writeBuffer();
    const zip = await JSZip.loadAsync(buffer);
    // it cannot read the shapes in a chart when they have a picture
    zip.file('xl/drawings/_rels/drawing2.xml.rels', rels({}).replace(/<Relationship .*\/>/, ''));
    zip.remove('xl/drawings/_rels/drawing2.xml.rels');
    const wb = new Original.Workbook();
    await wb.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
    expect(wb.getWorksheet('Report').getImages()).to.have.length(3);
  });
});
