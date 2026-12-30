// What a file has and oxcel does not model must still be right after the values, the sheets, the rows
// and the columns have changed.
const JSZip = require('jszip');
const {build, check, chart, drawing, anchor, chartFrame, rels, types} = require('./package');
const {everything, THREAD, MAIN, SHEET, REL} = require('./everything');
const {patch, fileOf, SHEET: SHEET1} = require('./edit-xml');
const {load, write, all, loadAll, replace, features, sheetText, byType, only, MACROS} = require('./kept');

const ExcelJS = verquire('exceljs');

const PIVOT = /pivotTable\+xml/;
const CACHE = /pivotCacheDefinition\+xml/;

describe('pivot tables of a file', function() {
  this.timeout(20000);

  const isRefreshed = file => only(file, CACHE).includes('refreshOnLoad="1"');

  it('are calculated again by Excel only if their data has changed', async () => {
    const wb = await loadAll();
    expect(isRefreshed(await write(wb))).to.equal(false);
    wb.getWorksheet('Data').getCell('F9').value = 'outside';
    expect(isRefreshed(await write(wb))).to.equal(false);
    wb.getWorksheet('Data').getCell('C2').value = 11;
    expect(isRefreshed(await write(wb))).to.equal(true);
  });

  it('of many ranges are calculated again if the data of one of them has changed, and none is gone', async () => {
    const NAME = 'xl/pivotCache/pivotCacheDefinition1.xml';
    const run = async (edit, isSet, more = '') => {
      const wb = await loadAll(parts => {
        const [source] = /<cacheSource.*<\/cacheSource>/.exec(parts[NAME][0]);
        const sets = `<rangeSet i1="0" ref="A1:B4" sheet="Data"/><rangeSet i1="1" ref="K7:L8" sheet="Pivot"/><rangeSet i1="2" name="More"/>${more}`;
        replace(parts, NAME, source, `<cacheSource type="consolidation"><consolidation><rangeSets count="${more ? 4 : 3}">${sets}</rangeSets></consolidation></cacheSource>`);
        if (more) {
          const far = `<Relationship Id="rId9" Type="${REL}/externalLinkPath" Target="file:///far.xlsx" TargetMode="External"/>`;
          replace(parts, 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', '</Relationships>', `${far}</Relationships>`);
        }
        if (isSet) replace(parts, NAME, 'refreshedBy="Ana"', 'refreshedBy="Ana" refreshOnLoad="1"');
        replace(parts, 'xl/workbook.xml', '<definedName name="Slicer_Region">', '<definedName name="More">Data!$P$1:$Q$2</definedName><definedName name="Slicer_Region">');
      });
      const [data, pivot] = ['Data', 'Pivot'].map(name => wb.getWorksheet(name));
      edit({wb, data, pivot});
      const file = await write(wb);
      const again = await write(wb);
      expect(only(again, CACHE)).to.equal(only(file, CACHE));
      return [isRefreshed(file), [...only(file, CACHE).matchAll(/<rangeSet i1="\d" ([^>]*)\/>/g)].map(([, text]) => text)];
    };
    const same = ['ref="A1:B4" sheet="Data"', 'ref="K7:L8" sheet="Pivot"', 'name="More"'];
    expect(await run(() => {})).to.deep.equal([false, same]);
    expect(await run(() => {}, true)).to.deep.equal([true, same]);
    // in another file
    expect(await run(() => {}, false, '<rangeSet i1="3" ref="A1:B2" sheet="Far" r:id="rId9"/>')).to.deep.equal([false, [...same, 'ref="A1:B2" sheet="Far" r:id="rId9"']]);
    expect((await run(({data}) => (data.getCell('F9').value = 'outside')))[0]).to.equal(false);
    // one of each
    expect((await run(({data}) => (data.getCell('B3').value = 1)))[0]).to.equal(true);
    expect((await run(({pivot}) => (pivot.getCell('L8').value = 1)))[0]).to.equal(true);
    expect((await run(({data}) => (data.getCell('Q2').value = 1)))[0]).to.equal(true);
    // new names and places
    expect(await run(({data}) => (data.name = 'New'))).to.deep.equal([false, ['ref="A1:B4" sheet="New"', ...same.slice(1)]]);
    const below = ({pivot}) => {
      pivot.getCell('A30').value = 'end';
      pivot.insertRow(1, []);
    };
    expect(await run(below)).to.deep.equal([false, [same[0], 'ref="K8:L9" sheet="Pivot"', same[2]]]);
    // one is gone, and another one has changed
    for (const isSet of [false, true]) {
      const change = data => (data.getCell('B3').value = 1);
      const lost = [
        ({wb, data, pivot}) => {
          pivot.getCell('L8').value = 1;
          wb.removeWorksheet(data.id);
        },
        ({data, pivot}) => {
          change(data);
          pivot.getCell('A30').value = 'end';
          pivot.spliceRows(7, 2);
        },
        ({data, pivot}) => {
          pivot.getCell('L8').value = 1;
          data.getCell('Z1').value = 'end';
          data.spliceColumns(16, 2);
        },
      ];
      // eslint-disable-next-line no-await-in-loop
      for (const edit of lost) expect((await run(edit, isSet))[0]).to.equal(false);
    }
  });

  it('have their number formats, that get other numbers in the new file', async () => {
    const custom = parts => {
      const own = '<numFmts count="3"><numFmt numFmtId="170" formatCode="0.0 &quot;kg&quot;"/><numFmt numFmtId="171" formatCode="yyyy/mm"/><numFmt numFmtId="172" formatCode="0.000"/></numFmts><fonts count="2">';
      replace(parts, 'xl/styles.xml', '<fonts count="2">', own);
      replace(parts, 'xl/styles.xml', '<xf numFmtId="14"', '<xf numFmtId="172"');
      replace(parts, 'xl/pivotTables/pivotTable1.xml', 'name="Sum" fld="2"', 'name="Sum > 0" fld="2" numFmtId="170"');
      replace(parts, 'xl/pivotCache/pivotCacheDefinition1.xml', 'name="Day" numFmtId="14"', 'name="Day" numFmtId="171"');
    };
    for (const options of [undefined, {useStyles: false}]) {
      const file = await write(await loadAll(custom), {...MACROS, ...options});
      const codeOf = id => new RegExp(`<numFmt numFmtId="${id}" formatCode="([^"]*)"`).exec(file.text('xl/styles.xml'))[1];
      const idOf = (type, name) => new RegExp(`name="${name}"[^>]*? numFmtId="(\\d+)"`).exec(only(file, type))[1];
      expect(codeOf(idOf(PIVOT, 'Sum > 0'))).to.equal('0.0 &quot;kg&quot;');
      expect(codeOf(idOf(CACHE, 'Day'))).to.equal('yyyy/mm');
    }
  });

  it('follow the new name of the sheet with their data', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').name = 'It\'s & new';
    const file = await write(wb);
    expect(only(file, CACHE)).to.include('sheet="It&apos;s &amp; new"');
    expect(isRefreshed(file)).to.equal(false);
  });

  it('stay as they were if the name of their data has no cells of a sheet', async () => {
    const wb = await loadAll(parts => {
      replace(parts, 'xl/workbook.xml', '</definedNames>', '<definedName name="Loose">$A$1:$C$3</definedName></definedNames>');
      replace(parts, 'xl/pivotCache/pivotCacheDefinition1.xml', 'ref="A1:D4" sheet="Data"', 'name="Loose"');
    });
    wb.getWorksheet('Data').getCell('C2').value = 11;
    const file = await write(wb);
    expect(only(file, CACHE)).to.include('<worksheetSource name="Loose"/>');
  });

  it('stay as they were without their data', async () => {
    const wb = await loadAll();
    wb.removeWorksheet('Data');
    const file = await write(wb);
    expect(byType(file, PIVOT)).to.have.length(1);
    // Excel could only say that it is not there
    expect(isRefreshed(file)).to.equal(false);
  });

  it('go away with their sheet, with their slicers and their data', async () => {
    const wb = await loadAll();
    wb.removeWorksheet('Pivot');
    const file = await write(wb);
    expect(byType(file, /pivot|timeline/)).to.deep.equal([]);
    // the slicer of the table stays
    expect(only(file, /slicerCache\+xml/)).to.include('Slicer_Total');
    expect(file.text('xl/workbook.xml')).not.to.include('<pivotCache');
  });

  it('are two in a copy of the sheet, with the same data', async () => {
    const wb = await loadAll();
    wb.addWorksheet('Copy').model = {...wb.getWorksheet('Pivot').model, name: 'Copy'};
    const file = await write(wb);
    expect(byType(file, PIVOT)).to.have.length(2);
    expect(byType(file, CACHE)).to.have.length(1);
    expect(byType(file, /slicer\+xml/)).to.have.length(2);
    expect(features(wb)).to.include('slicers');
    const charts = byType(file, /drawingml\.chart\+xml/).map(file.text);
    expect(charts.map(text => /<c:name>([^<]*)/.exec(text)[1])).to.have.members([
      '[Book1.xlsm]Pivot!PivotTable1',
      '[Book1.xlsm]Copy!PivotTable1',
    ]);
  });

  it('take their data to another workbook', async () => {
    const wb = await loadAll();
    const other = new ExcelJS.Workbook();
    other.addWorksheet('First');
    other.addWorksheet('Pivot').model = wb.getWorksheet('Pivot').model;
    const file = await write(other, {});
    expect(byType(file, PIVOT)).to.have.length(1);
    expect(byType(file, CACHE)).to.have.length(1);
    expect(file.text('xl/workbook.xml')).to.match(/<pivotCaches><pivotCache cacheId="\d+" r:id="rId\d+"\/><\/pivotCaches>/);
    expect(byType(file, /slicer|timeline/)).to.deep.equal([]);
    expect(features(other)).to.include('elements');
  });

  it('live with a pivot table of oxcel', async () => {
    const wb = await loadAll();
    const {warn} = console;
    console.warn = () => {};
    try {
      const source = wb.addWorksheet('Source');
      source.addRows([['A', 'B', 'C'], ['a', 'b', 1], ['c', 'd', 2]]);
      wb.addWorksheet('New').addPivotTable({sourceSheet: source, rows: ['A'], columns: ['B'], values: ['C'], metric: 'sum'});
    } finally {
      console.warn = warn;
    }
    const file = await write(wb);
    expect(byType(file, PIVOT)).to.have.length(2);
    const ids = file.text('xl/workbook.xml').match(/<pivotCache cacheId="\d+"/g);
    expect(new Set(ids).size).to.equal(2);
  });

  it('keep their chart, which is a normal chart without them', async () => {
    const wb = await loadAll();
    expect(only(await write(wb), /drawingml\.chart\+xml/)).to.include('<c:pivotSource><c:name>[Book1.xlsm]Pivot!PivotTable1<');
    wb.getWorksheet('Pivot').name = 'Other name';
    expect(only(await write(wb), /drawingml\.chart\+xml/)).to.include('Other name!PivotTable1<');
    const none = await loadAll(parts => {
      delete parts['xl/pivotTables/pivotTable1.xml'];
      replace(parts, 'xl/worksheets/_rels/sheet2.xml.rels', /<Relationship Id="rId1"[^>]*>/.exec(parts['xl/worksheets/_rels/sheet2.xml.rels'])[0], '');
    });
    const file = await write(none);
    expect(only(file, /drawingml\.chart\+xml/)).not.to.include('pivotSource');
    // and no slicer without its pivot table
    expect(only(file, /slicerCache\+xml/)).to.include('Slicer_Total');
    expect(features(none)).to.include('slicers');
  });
});

describe('notes, conversations and controls of a file', function() {
  this.timeout(20000);

  const threads = file => byType(file, /threadedcomments/).map(file.text);

  it('stay with the cell when a row comes in', async () => {
    const wb = await loadAll();
    const ws = wb.getWorksheet('Data');
    const {note} = ws.getCell('A3');
    ws.spliceRows(1, 0, ['new']);
    ws.getCell('A4').note = note;
    const file = await write(wb);
    expect(threads(file)[0].match(/ ref="\w+"/g)).to.deep.equal([' ref="A4"', ' ref="A4"']);
    const comments = only(file, /\.comments\+xml/);
    expect(comments).to.match(new RegExp(`<comment ref="A4"[^>]* xr:uid="${THREAD}"`));
    expect(comments).to.include(`<author>tc=${THREAD}</author>`);
  });

  it('lose the conversation with its note, and say so', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').getCell('A3').note = 'another text';
    const file = await write(wb);
    expect(threads(file)).to.deep.equal([]);
    expect(only(file, /\.comments\+xml/)).not.to.include('tc=');
    expect(features(wb)).to.include('comments');
  });

  it('have other ids in a copy of the sheet', async () => {
    const wb = await loadAll();
    wb.addWorksheet('Copy').model = {...wb.getWorksheet('Data').model, name: 'Copy'};
    const file = await write(wb);
    const ids = threads(file).map(text => / id="([^"]*)"/.exec(text)[1]);
    expect(ids).to.have.length(2);
    expect(ids).to.include(THREAD);
    expect(new Set(ids).size).to.equal(2);
    // one list of people
    expect(byType(file, /person\+xml/)).to.have.length(1);
  });

  it('share the VML with the controls', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').getCell('C4').note = 'one more';
    const file = await write(wb);
    const [name] = file.names.filter(part => /\.vml$/.test(part) && file.text(part).includes('ObjectType="Note"'));
    const text = file.text(name);
    expect(text.match(/ObjectType="\w+"/g).sort()).to.deep.equal(
      ['ObjectType="Button"', 'ObjectType="Note"', 'ObjectType="Note"', 'ObjectType="Note"', 'ObjectType="Pict"'].sort()
    );
    const ids = text.match(/<v:shape id="[^"]*"/g);
    expect(new Set(ids).size).to.equal(ids.length);
  });

  it('keep the controls of a sheet that has lost its notes', async () => {
    const wb = await loadAll();
    const ws = wb.getWorksheet('Data');
    ['A2', 'A3', 'B3'].forEach(address => {
      const {value} = ws.getCell(address);
      ws.getRow(+address[1]).getCell(address[0]).note = undefined;
      ws.getCell(address).value = value;
    });
    const file = await write(wb);
    expect(sheetText(file, 'Data')).to.include('<control ');
    expect(byType(file, /controlproperties\+xml/)).to.have.length(1);
  });

  it('follow the name of the sheet in the links of a control', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').name = 'New name';
    const file = await write(wb);
    expect(only(file, /controlproperties\+xml/)).to.include('fmlaLink="&apos;New name&apos;!$C$2"');
  });
});

describe('many sheets that are almost the same', function() {
  this.timeout(20000);

  // more than there is a list for in keep/xml.js, and some are the same
  const COUNT = 50;
  const own = i => `<ignoredErrors><ignoredError sqref="A${10 + (i % 40)}" numberStoredAsText="1"/></ignoredErrors>`;
  const make = async () => {
    const wb = new ExcelJS.Workbook();
    for (let i = 0; i < COUNT; i++) wb.addWorksheet(`Sheet ${10 + i}`).getCell('A1').value = i;
    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    for (let i = 0; i < COUNT; i++) {
      const name = `xl/worksheets/sheet${i + 1}.xml`;
      const text = await zip.file(name).async('string');
      zip.file(name, text.replace('</worksheet>', `${own(i)}</worksheet>`));
    }
    return zip.generateAsync({type: 'nodebuffer'});
  };
  const ownOf = async buffer => {
    const zip = await JSZip.loadAsync(buffer);
    const texts = await Promise.all(Array.from({length: COUNT}, (_, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`).async('string')));
    return texts.map(text => (/<ignoredErrors>.*<\/ignoredErrors>/.exec(text) || [])[0]);
  };

  it('keep what each one has, also when two files are read at once', async () => {
    const file = await make();
    const each = Array.from({length: COUNT}, (_, i) => own(i));
    expect(await ownOf(file)).to.deep.equal(each);
    const books = await Promise.all([0, 1, 2].map(async () => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(file);
      return wb;
    }));
    for (const wb of books) expect(await ownOf(await wb.xlsx.writeBuffer())).to.deep.equal(each);
    expect(verquire('xlsx/keep/xml').indexes.places).to.equal(undefined);
  });
});

describe('sheets, rows and columns that change', function() {
  this.timeout(20000);

  it('move what the sheet has', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').spliceRows(2, 0, [], []);
    const file = await write(wb);
    const text = sheetText(file, 'Data');
    expect(text).to.include('<xm:f>Data!A4:C4</xm:f><xm:sqref>F4</xm:sqref>');
    expect(text).to.include('<protectedRange sqref="A4:B6"');
    expect(text).to.include('<cellWatch r="C4"/>');
    expect(text).to.include('<ignoredError sqref="A4:A6"');
    expect(text).to.include('<inputCells r="C4"');
    expect(text).to.include('<sortState ref="J4:K6">');
    expect(text).to.match(/<row r="4"[^>]* thickBot="1"/);
    expect(only(file, CACHE)).to.include('ref="A1:D6"');
    expect(only(file, CACHE)).to.include('refreshOnLoad="1"');
    expect(text).to.include('<c r="M4" cm="1"');
  });

  it('take away what was in the rows that are gone', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').spliceRows(2, 1);
    const text = sheetText(await write(wb), 'Data');
    expect(text).not.to.include('F3</xm:sqref>');
    expect(text).to.include('<xm:f>Data!A2:C2</xm:f><xm:sqref>F2</xm:sqref>');
    expect(text).not.to.include('<cellWatch');
    expect(text).to.include('<protectedRange sqref="A2:B3"');
    expect(text).not.to.include(' vm=');
  });

  it('move the columns too', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').spliceColumns(1, 0, []);
    const file = await write(wb);
    const text = sheetText(file, 'Data');
    expect(text).to.include('<xm:f>Data!B2:D2</xm:f><xm:sqref>G2</xm:sqref>');
    expect(text).to.include('<brk id="4"');
    expect(only(file, CACHE)).to.include('ref="B1:E4"');
  });

  it('move charts and what they show', async () => {
    const wb = await load(
      await build({
        sheets: [{name: 'Data'}, {name: 'Report', drawing: '../drawings/drawing1.xml'}],
        parts: {
          'xl/drawings/drawing1.xml': [drawing(anchor([3, 5], chartFrame(2, 'rId1'))), types.drawing],
          'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['chart', '../charts/chart1.xml']}),
          'xl/charts/chart1.xml': [chart(), types.chart],
        },
      })
    );
    const [, row] = /\$[A-Z]+\$(\d+)/.exec(chart());
    wb.getWorksheet('Data').spliceRows(1, 0, ['a title'], ['another']);
    wb.getWorksheet('Report').spliceRows(1, 0, ['a title']);
    wb.getWorksheet('Report').spliceColumns(1, 1);
    const file = await write(wb, {});
    expect(only(file, /drawingml\.chart\+xml/)).to.match(new RegExp(`\\$[A-Z]+\\$${+row + 2}\\b`));
    const place = file.text(file.drawingOf('Report'));
    expect(place).to.match(/<xdr:from><xdr:col>2<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>6</);
  });

  it('make one move of many rows that come one by one', async () => {
    const wb = await loadAll();
    const ws = wb.getWorksheet('Data');
    for (let i = 0; i < 500; i++) ws.insertRow(2 + i, [i]);
    expect(ws.model.preserved.moves).to.deep.equal([{axis: 'row', start: 2, removed: 0, inserted: 500}]);
    expect(sheetText(await write(wb), 'Data')).to.include('<cellWatch r="C502"/>');
  });

  it('leave what a sheet consolidates of another workbook as it is', async () => {
    const refs = [
      '<dataRef ref="A5:B9" sheet="Other" r:id="rId7"/>',
      '<dataRef ref="A5:B9" sheet="Data" r:id="rId7"/>',
      '<dataRef name="Sales" r:id="rId7"/>',
      '<dataRef ref="A5:B9" sheet="Data"/>',
    ];
    const after = `<dataConsolidate><dataRefs count="4">${refs.join('')}</dataRefs></dataConsolidate>`;
    const link = ['http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath', 'other.xlsx', 'External'];
    const wb = await load(await build({sheets: [{name: 'Data', after, rels: {rId7: link}}]}));
    const [sheet] = wb.worksheets;
    sheet.spliceRows(1, 0, []);
    sheet.name = 'New';
    const file = await write(wb);
    const own = '<dataRef ref="A6:B10" sheet="New"/>';
    expect(sheetText(file, 'New')).to.include([...refs.slice(0, 3), own].join(''));
  });

  it('do not change the file that the model came from', async () => {
    const wb = await loadAll();
    const other = new ExcelJS.Workbook();
    other.model = wb.model;
    other.getWorksheet('Data').spliceRows(1, 0, []);
    expect(wb.getWorksheet('Data').model.preserved).not.to.have.property('moves');
  });
});

describe('dynamic arrays, pictures in cells and other marks of a cell', function() {
  this.timeout(20000);

  it('go away with the value', async () => {
    const wb = await loadAll();
    const ws = wb.getWorksheet('Data');
    ws.getCell('M2').value = 5;
    ws.getCell('N2').value = 'no picture';
    const text = sheetText(await write(wb), 'Data');
    expect(text).not.to.match(/ [cv]m="/);
  });

  it('stay when only the result is another', async () => {
    const wb = await loadAll();
    const cell = wb.getWorksheet('Data').getCell('M2');
    cell.value = {...cell.value, result: 'West'};
    expect(sheetText(await write(wb), 'Data')).to.match(/<c r="M2" cm="1" t="str"><f t="array" ref="M2:M3">[^<]*<\/f><v>West</);
  });

  it('mean nothing in another workbook', async () => {
    const wb = await loadAll();
    const other = new ExcelJS.Workbook();
    other.addWorksheet('Data').model = {...wb.getWorksheet('Data').model, media: []};
    const file = await write(other, {});
    // a dynamic array and a picture are in the model, so they get numbers of the new workbook
    expect(sheetText(file, 'Data').match(/ [cv]m="\d+"/g)).to.deep.equal([' cm="1"', ' vm="1"']);
    expect(only(file, /rdrichvalue\+xml/).match(/<rv /g)).to.have.length(1);
  });

  it('go together with a dynamic array that is new', async () => {
    const value = {formula: '_xlfn.UNIQUE(A2:A9)', result: 1, shareType: 'array', ref: 'P2:P3', isDynamic: true};
    const cellOf = (file, address) => new RegExp(`<c r="${address}"[^>]*>`).exec(sheetText(file, 'Data'))[0];
    const wb = await loadAll();
    wb.getWorksheet('Data').getCell('P2').value = value;
    const file = await write(wb);
    expect(cellOf(file, 'P2')).to.include(' cm="1"');
    expect(cellOf(file, 'N2')).to.include(' vm="1"');

    // the list of the file has pictures only
    const other = await loadAll(parts => {
      parts['xl/metadata.xml'][0] = parts['xl/metadata.xml'][0]
        .replace(/<metadataType name="XLDAPR".*?\/>/, '')
        .replace('metadataTypes count="2"', 'metadataTypes count="1"')
        .replace(/<futureMetadata name="XLDAPR".*?<\/futureMetadata>/, '')
        .replace(/<cellMetadata.*?<\/cellMetadata>/, '')
        .replace('<rc t="2"', '<rc t="1"');
    });
    expect(other.getWorksheet('Data').getCell('M2').value.isDynamic).to.equal(undefined);
    other.getWorksheet('Data').getCell('M2').value = 1;
    other.getWorksheet('Data').getCell('P2').value = value;
    const written = await write(other);
    expect(cellOf(written, 'P2')).to.include(' cm="1"');
    expect(cellOf(written, 'N2')).to.include(' vm="1"');
    const list = only(written, /sheetMetadata/);
    expect(list).to.match(/<metadataTypes count="2">.*XLRICHVALUE.*XLDAPR.*<\/metadataTypes>/s);
    expect(list).to.include('<cellMetadata count="1"><bk><rc t="2" v="0"/></bk></cellMetadata><valueMetadata');
    const again = await load(await other.xlsx.writeBuffer());
    expect(again.getWorksheet('Data').getCell('P2').value.isDynamic).to.equal(true);
  });

  it('takes no time to add one to a list that is broken or hostile', () => {
    const {DynamicArrays} = verquire('xlsx/dynamic-arrays');
    const {KeptMetadata} = verquire('xlsx/metadata');
    const many = '<metadataTypes count="1">'.repeat(20000);
    const lists = [
      many,
      `<metadata>${many}</metadata>`,
      `<metadata><metadataTypes${' count="1"'.repeat(20000)}><metadataType/></metadataTypes></metadata>`,
      `<metadata><metadataTypes x='${' count="1"'.repeat(20000)}'><metadataType/></metadataTypes></metadata>`,
      `<metadata>${'<futureMetadata name="x"><bk/></futureMetadata>'.repeat(5000)}</metadata>`,
      '',
    ];
    const start = Date.now();
    const numbers = lists.map(xml => new DynamicArrays(new KeptMetadata(xml)).use());
    expect(numbers).to.deep.equal([undefined, undefined, 1, 1, undefined, undefined]);
    expect(Date.now() - start).to.be.below(5000);
  });

  it('keep the reading of a text', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').getCell('A9').value = '東京';
    const file = await write(wb);
    const text = file.text('xl/sharedStrings.xml');
    // the first font is that of the workbook
    expect(/<font>.*?<\/font>/.exec(file.text('xl/styles.xml'))[0]).not.to.include('<b/>');
    expect(text.match(/<rPh /g)).to.have.length(1);
    expect(text).to.include('<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr ');
    wb.getWorksheet('Data').getCell('A9').value = '大阪';
    wb.getWorksheet('Data').getCell('L2').value = '大阪';
    expect((await write(wb)).text('xl/sharedStrings.xml')).not.to.include('<rPh');
  });
});

describe('formats that others find by their position', function() {
  this.timeout(20000);

  it('keep it, and new ones come after them', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Pivot').addConditionalFormatting({
      ref: 'A1:A3',
      rules: [{type: 'expression', priority: 1, formulae: ['A1=1'], style: {font: {italic: true}}}],
    });
    const before = await check(await all());
    const file = await write(wb);
    const dxfs = name => name.text('xl/styles.xml').split('<dxf>').length - 1;
    expect(dxfs(file)).to.equal(dxfs(before) + 1);
    expect(sheetText(file, 'Pivot')).to.include(`dxfId="${dxfs(before)}"`);
  });
});

describe('a file that cannot have all', function() {
  this.timeout(20000);

  it('has no macros, nor what needs them, in an .xlsx', async () => {
    const wb = await loadAll();
    const file = await write(wb, {});
    expect(byType(file, /vbaProject|macrosheet|dialogsheet/i)).to.deep.equal([]);
    expect(file.names.filter(name => /customUI/.test(name))).to.deep.equal([]);
    expect(file.sheets.map(({name}) => name)).to.deep.equal(['Data', 'Pivot']);
    expect(features(wb)).to.deep.equal(['macros', 'ribbon', 'sheets', 'signatures']);
    wb.warnings.forEach(({message, count}) => {
      expect(message).to.be.a('string');
      expect(count).to.be.above(0);
    });
  });

  it('says what a missing part takes with it', async () => {
    const wb = await loadAll(parts => {
      delete parts['xl/ctrlProps/ctrlProp1.xml'];
      delete parts['xl/connections.xml'];
      delete parts['xl/printerSettings/printerSettings1.bin'];
    });
    expect(features(wb)).to.include.members(['parts', 'controls', 'signatures']);
    await write(wb);
  });

  it('is read without the rest if it is a strict one', async () => {
    const wb = await loadAll(parts => {
      parts['xl/workbook.xml'][0] = parts['xl/workbook.xml'][0].split(MAIN).join('http://purl.oclc.org/ooxml/spreadsheetml/main');
    });
    expect(features(wb)).to.deep.equal(['strict']);
  });
});

describe('a bad file with much to keep', function() {
  this.timeout(20000);

  const names = async (wb, options) => (await write(wb, options)).names;

  it('cannot take the place of a part of oxcel, or leave the package', async () => {
    const wb = await loadAll(parts => {
      const move = (from, to, target) => {
        parts[to] = parts[from];
        delete parts[from];
        replace(parts, 'xl/_rels/workbook.xml.rels', target, to.replace(/^xl\//, ''));
      };
      move('xl/connections.xml', 'xl/comments5.xml', 'connections.xml');
      move('xl/persons/person.xml', 'xl/theme/_rels/x.rels', 'persons/person.xml');
    });
    wb.addWorksheet('More').getCell('A1').note = 'x';
    const file = await names(wb);
    expect(new Set(file.map(name => name.toLowerCase())).size).to.equal(file.length);
    file.forEach(name => expect(name).not.to.match(/\.\.|^\/|\\/));
  });

  it('cannot bring macros into an .xlsx with another type or rel', async () => {
    const wb = await loadAll(parts => {
      parts['xl/connections.xml'][1] = types.vba;
      parts['customXml/itemProps1.xml'][1] = 'application/vnd.ms-excel.macrosheet+xml';
    });
    const file = await write(wb, {});
    expect(byType(file, /vba|macro/i)).to.deep.equal([]);
  });

  it('keeps links that go outside as they are, and opens none', async () => {
    const link = `<Relationship Id="rId50" Type="${REL}/xmlMaps" Target="file:///etc/passwd" TargetMode="External"/></Relationships>`;
    const wb = await loadAll(parts => replace(parts, 'xl/_rels/workbook.xml.rels', '</Relationships>', link));
    const file = await write(wb);
    const found = Object.values(file.rels['xl/workbook.xml']).find(({Type}) => /xmlMaps$/.test(Type));
    expect(found).to.include({Target: 'file:///etc/passwd', TargetMode: 'External'});
  });

  it('respects the limit of the size', async () => {
    const {OXCEL_MAX_UNPACKED_MB: old} = process.env;
    process.env.OXCEL_MAX_UNPACKED_MB = '1';
    try {
      const buffer = await all(parts => (parts['xl/model/item.data'][0] = Buffer.alloc(3e6)));
      const error = await load(buffer).then(() => null, e => e);
      expect(error && error.message).to.include('OXCEL_MAX_UNPACKED_MB');
    } finally {
      if (old === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
      else process.env.OXCEL_MAX_UNPACKED_MB = old;
    }
  });

  describe('made to take minutes', () => {
    const LONG = 100000;
    const sheet = (from, to) => parts => replace(parts, 'xl/worksheets/sheet1.xml', from, to);
    const cache = (from, to) => parts => replace(parts, 'xl/pivotCache/pivotCacheDefinition1.xml', from, to);
    const vml = to => parts => replace(parts, 'xl/drawings/vmlDrawing1.vml', '</xml>', `${to}</xml>`);
    const columns = Array.from({length: 16000}, (_, i) => `<col min="${i + 1}" max="${i + 1}" width="${9 + (i % 7)}" customWidth="1" bestFit="1"/>`).join('');
    const slow = {
      'a sparkline with a long word': sheet('Data!A2:C2', 'a'.repeat(LONG)),
      'a sparkline with many quotes': sheet('Data!A2:C2', "'".repeat(LONG)),
      'a sparkline with many exclamation marks': sheet('Data!A2:C2', '!'.repeat(LONG)),
      'a long list of ranges': sheet('<protectedRange sqref="A2:B4"', `<protectedRange sqref="${'A1 '.repeat(LONG)}"`),
      'many small elements': sheet('<cellWatch r="C2"/>', '<cellWatch r="C2"/>'.repeat(LONG)),
      'deep elements': sheet('<ext uri="{05C60535', `${'<ext>'.repeat(2000)}${'</ext>'.repeat(2000)}<ext uri="{05C60535`),
      'many spaces in a tag': sheet('<cellWatch r="C2"/>', `<cellWatch${' '.repeat(LONG)}r="C2"/>`),
      'many marks in a text': sheet('t="str"><v>South', `t="str"><v>${' cm="1"'.repeat(LONG)}`),
      'many spaces in a pivot table': cache('refreshedBy="Ana"', `refreshedBy="Ana"${' '.repeat(LONG)}`),
      'many starts of a source': cache('<cacheFields', `<!--${'<worksheetSource '.repeat(LONG)}--><cacheFields`),
      'many tags that nobody closes in the VML': vml(`<v:shape id="x"><v:textbox>${'<br>'.repeat(LONG)}</v:textbox></v:shape>`),
      'many starts of an anchor in the VML': vml(`<v:shape id="x"><x:a>${'x:Anchor '.repeat(LONG)}</x:a></v:shape>`),
      'a long name of an author': parts => replace(parts, 'xl/comments1.xml', '<author>Ana', `<author>${'tc='.repeat(LONG)}`),
      'many readings of a text': parts =>
        replace(parts, 'xl/sharedStrings.xml', '<phoneticPr', `${'<rPh sb="0" eb="1"><t>a</t></rPh>'.repeat(LONG / 10)}<phoneticPr`),
      'many columns': sheet('<col min="1" max="1" width="12.5" customWidth="1" phonetic="1"/>', columns),
      'many people': parts => replace(parts, 'xl/persons/person.xml', '<person ', `${'<person displayName="a" id="b"/>'.repeat(LONG)}<person `),
    };
    Object.keys(slow).forEach(name =>
      it(`takes no time for ${name}`, async () => {
        const wb = await loadAll(slow[name]);
        wb.getWorksheet('Data').name = 'Other';
        wb.getWorksheet('Other').spliceRows(1, 0, []);
        await wb.xlsx.writeBuffer(MACROS);
      }).timeout(4000)
    );
  });
});

describe('a sheet with macros of Excel 4.0', function() {
  this.timeout(20000);
  const RICH = '<r><t xml:space="preserve">one </t></r><r><rPr><b/></rPr><t>two</t></r>';
  const cells = [
    '<cols><col min="1" max="1" width="30" style="2" customWidth="1"/></cols>',
    '<sheetData><row r="1" s="2" customFormat="1"><c r="A1" s="2" t="s"><v>3</v></c><c r="B1" t="s"><v>2</v></c><c r="C1" t="s"><v>3</v></c></row>',
    '<row r="2"><c r="A2" s="1"><f>ALERT(Data!A2,2)</f><v>3</v></c><c r="B2" s="99"><v>3</v></c><c r="C2" t="str"><v>3</v></c></row></sheetData>',
  ].join('');
  const read = () =>
    loadAll(parts => {
      replace(parts, 'xl/macrosheets/sheet1.xml', '<sheetData/>', cells);
      replace(parts, 'xl/sharedStrings.xml', '</sst>', `<si>${RICH}</si><si><t>Macro &amp; co</t></si></sst>`);
    });
  // what each cell says in the new file, and its look
  const seen = file => {
    const text = only(file, /macrosheet/);
    const strings = allOf(file.text('xl/sharedStrings.xml'), /<si>(.*?)<\/si>/g);
    const styles = file.text('xl/styles.xml');
    const fonts = allOf(styles, /<font>(.*?)<\/font>/g);
    const formats = allOf(/<cellXfs.*<\/cellXfs>/.exec(styles)[0], /<xf ([^>]*)>/g);
    const lookOf = id => ({isBold: /<b\/>/.test(fonts[/fontId="(\d+)"/.exec(formats[id])[1]]), numFmtId: /numFmtId="(\d+)"/.exec(formats[id])[1]});
    const found = {row: lookOf(/<row r="1" s="(\d+)"/.exec(text)[1]), col: lookOf(/<col [^>]*style="(\d+)"/.exec(text)[1])};
    text.replace(/<c r="(\w+)"(?: s="(\d+)")?(?: t="(\w+)")?>(?:<f>(.*?)<\/f>)?<v>(\d+)<\/v>/g, (_all, address, style, type, formula, value) => {
      found[address] = {...(style && lookOf(style)), formula, value: type === 's' ? strings[value] : +value};
    });
    return found;
  };
  const allOf = (text, pattern) => Array.from(text.matchAll(pattern), ([, found]) => found);
  const HEADING = {isBold: true, numFmtId: '0'};
  const PLAIN = {isBold: false, numFmtId: '0'};
  const expected = {
    row: HEADING,
    col: HEADING,
    A1: {...HEADING, formula: undefined, value: '<t>Macro &amp; co</t>'},
    C1: {formula: undefined, value: '<t>Macro &amp; co</t>'},
    A2: {isBold: false, numFmtId: '14', formula: 'ALERT(Data!A2,2)', value: 3},
    // this one is not in the file
    B2: {...PLAIN, formula: undefined, value: 3},
    C2: {formula: undefined, value: 3},
  };

  it('has the same texts and looks when the other sheets have others', async () => {
    const changes = [
      () => {},
      // the same texts in many rows go together at the end
      ({worksheets: [sheet]}) => {
        for (let i = 0; i < 6000; i++) sheet.getCell(i + 10, 20).value = `text ${i % 3000}`;
        sheet.getCell('T9').value = 'Macro & co';
        for (let i = 0; i < 50; i++) sheet.getCell(i + 10, 21).font = {size: i + 5, italic: true};
      },
    ];
    for (const change of changes) {
      const wb = await read();
      change(wb);
      const [first, second] = [await write(wb), await write(wb)].map(seen);
      const {B1, ...others} = first;
      expect(others).to.deep.equal(expected);
      expect(B1.value).to.match(/^<r>.*one .*<b\/>.*two<\/t><\/r>$/);
      expect(second).to.deep.equal(first);
      const again = seen(await write(await load(await wb.xlsx.writeBuffer(MACROS))));
      expect(again).to.deep.equal(first);
    }
  });

  it('follows a sheet with a new name, and knows its texts without a list of them', async () => {
    const wb = await read();
    wb.getWorksheet('Data').name = 'New';
    expect(seen(await write(wb)).A2.formula).to.equal('ALERT(New!A2,2)');
    const {A1} = seen(await write(await read(), {...MACROS, useSharedStrings: false}));
    expect(A1).to.deep.equal(expected.A1);
    const plain = seen(await write(await read(), {...MACROS, useStyles: false}));
    expect([plain.row, plain.col, plain.A2.numFmtId]).to.deep.equal([PLAIN, PLAIN, '0']);
    expect(plain.A1.value).to.equal(expected.A1.value);
  });

  it('has formulas about itself, another one and any sheet, that stay as they are', async () => {
    const formula = 'Macro1!B2+Dialog1!A1+!A5+[1]Data!A2+B2+Data!A2+Pivot!A1+\'Macro1\'!$B$2:$B$3+SET.VALUE(!R1C1,Data!B3)';
    const formulaIn = async change => {
      const wb = await loadAll(parts => {
        replace(parts, 'xl/macrosheets/sheet1.xml', '<sheetData/>', `<sheetData><row r="1"><c r="A1"><f>${formula}</f></c></row></sheetData>`);
      });
      change(wb);
      return /<f>(.*)<\/f>/.exec(only(await write(wb), /macrosheet/))[1].replace(/&apos;/g, '\'');
    };
    expect(await formulaIn(() => {})).to.equal(formula);
    expect(await formulaIn(wb => (wb.getWorksheet('Data').name = 'New'))).to.equal(formula.replace(/([+,])Data!/g, '$1New!'));
    expect(await formulaIn(wb => wb.getWorksheet('Data').spliceRows(2, 0, [], []))).to.equal(formula.replace('+Data!A2', '+Data!A4').replace('Data!B3', 'Data!B5'));
    expect(await formulaIn(wb => wb.removeWorksheet('Pivot'))).to.equal(formula.replace('Pivot!A1', '#REF!'));
  });

  it('has its names: those of its macros, and those that only it has', async () => {
    const macros = '<definedName name="Start" function="1" xlm="1" functionGroupId="14">Macro1!$A$1</definedName><definedName name="Run" xlm="1" shortcutKey="r">Macro1!$B$2</definedName>';
    const own = '<definedName name="_xlnm.Print_Area" localSheetId="2">Macro1!$A$1:$B$9</definedName><definedName name="Loop" localSheetId="2">Macro1!$A$5</definedName><definedName name="Loop" localSheetId="2" hidden="1">Data!$A$2</definedName><definedName name="Box" localSheetId="3">Data!$A$2+1</definedName>';
    const wb = await loadAll(parts => replace(parts, 'xl/workbook.xml', '</definedNames>', `<definedName name="Loop">Data!$A$2</definedName>${macros}${own.replace('name="Loop" localSheetId="2" hidden', 'name="Other" localSheetId="2" hidden')}</definedNames>`));
    const namesOf = async options => {
      const text = (await write(wb, options)).text('xl/workbook.xml');
      return Array.from(text.matchAll(/<definedName name="([^"]*)"([^>]*)>([^<]*)</g), ([, name, attributes, formula]) =>
        [name, (/localSheetId="(\d+)"/.exec(attributes) || [])[1], formula, attributes.replace(/ localSheetId="\d+"/, '')]
      ).filter(([name]) => !/^(ExternalData|Slicer|_xlnm._Filter)/.test(name));
    };
    const expectedNames = [
      ['Loop', undefined, 'Data!$A$2', ''],
      ['Start', undefined, 'Macro1!$A$1', ' function="1" functionGroupId="14" xlm="1"'],
      ['Run', undefined, 'Macro1!$B$2', ' shortcutKey="r" xlm="1"'],
      ['_xlnm.Print_Area', '2', 'Macro1!$A$1:$B$9', ''],
      ['Loop', '2', 'Macro1!$A$5', ''],
      ['Other', '2', 'Data!$A$2', ' hidden="1"'],
      ['Box', '3', 'Data!$A$2+1', ''],
    ];
    expect(await namesOf()).to.deep.equal(expectedNames);
    expect(await namesOf({})).to.deep.equal([expectedNames[0]]);
    // the places of the sheets change, and so do the cells and the names of the others
    wb.addWorksheet('Last');
    wb.removeWorksheet('Pivot');
    wb.getWorksheet('Data').spliceRows(1, 0, []);
    wb.getWorksheet('Data').name = 'New';
    const moved = (await namesOf()).filter(([, place]) => place !== undefined);
    expect(moved).to.deep.equal([
      ['_xlnm.Print_Area', '1', 'Macro1!$A$1:$B$9', ''],
      ['Loop', '1', 'Macro1!$A$5', ''],
      ['Other', '1', 'New!$A$3', ' hidden="1"'],
      ['Box', '2', 'New!$A$3+1', ''],
    ]);
  });

  it('a name with its sheet anywhere in the formula goes with the sheet, and others stay', async () => {
    const gone = ['OFFSET(Macro1!$A$1,1,0)', 'Data!$A$1:MACRO1!$B$2', "SUM('Data:Macro1'!$A$1)", "1+'Macro1'!$A$1", 'Data!$A$1,Macro1!$A$1'];
    const stay = ['"Macro1!"&amp;Data!$A$1', 'Macro1+1', "'It''s Macro1'!$A$1", '#REF!+Data!$A$1'];
    const wb = await loadAll(parts => {
      const names = [...gone, ...stay].map((formula, i) => `<definedName name="n${i}">${formula}</definedName>`).join('');
      replace(parts, 'xl/workbook.xml', '</definedNames>', `${names}</definedNames>`);
    });
    const namesOf = async options =>
      [...(await write(wb, options)).text('xl/workbook.xml').matchAll(/<definedName name="n\d+">([^<]*)</g)].map(([, formula]) => formula);
    const kept = (await namesOf({})).map(text => text.replace(/&quot;/g, '"').replace(/&apos;/g, "'"));
    expect(kept).to.deep.equal(stay);
    expect(await namesOf()).to.have.length(gone.length + stay.length);
  });

  it('a formula made to take minutes does not', () => {
    const {sheetsOf} = verquire('xlsx/xform/book/defined-name-xform');
    const start = Date.now();
    ['a', "'", '"', '[', "''", 'a:', '!', "'a'"].forEach(text => sheetsOf(text.repeat(300000)));
    expect(Date.now() - start).to.be.below(2000);
    expect(sheetsOf("Jan:Mar!A1+'My ''x'''!A1+A1:Last!B2")).to.deep.equal(['jan', 'mar', "my 'x'", 'last']);
    expect(sheetsOf("[1]Macro1!A1+'[1]Macro1'!A1+Table1[[#All],[x]]")).to.deep.equal([]);
  });

  it('has its comments', async () => {
    const note = '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Bia</author></authors><commentList><comment ref="A1" authorId="0"><text><t>of a macro</t></text></comment></commentList></comments>';
    const shape = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s9001"><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>';
    const wb = await loadAll(parts => {
      replace(parts, 'xl/macrosheets/sheet1.xml', '<sheetData/>', '<sheetData/><legacyDrawing r:id="rId1"/>');
      parts['xl/macrosheets/_rels/sheet1.xml.rels'] = rels({rId1: [`${REL}/vmlDrawing`, '../drawings/vmlDrawing9.vml'], rId2: [`${REL}/comments`, '../comments9.xml']});
      parts['xl/drawings/vmlDrawing9.vml'] = [shape, 'application/vnd.openxmlformats-officedocument.vmlDrawing'];
      parts['xl/comments9.xml'] = [note, 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'];
    });
    const file = await write(await load(await wb.xlsx.writeBuffer(MACROS)));
    const texts = byType(file, /comments\+xml/).map(name => file.text(name));
    expect(texts.filter(text => text === note)).to.have.length(1);
    expect(texts.length).to.be.above(1);
    expect(wb.warnings.map(({feature}) => feature)).to.not.include('parts');
  });

  it('finds its conditional formats', async () => {
    const wb = await load(await build({
      sheets: [{name: 'Data'}],
      parts: {
        'xl/macrosheets/sheet1.xml': [
          '<xm:macrosheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData/><conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="1" priority="1"><formula>1</formula></cfRule></conditionalFormatting></xm:macrosheet>',
          'application/vnd.ms-excel.macrosheet+xml',
        ],
        'xl/styles.xml': [
          '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs><dxfs count="2"><dxf><font><b/></font></dxf><dxf><font><i/></font></dxf></dxfs></styleSheet>',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
        ],
      },
      workbookRels: {
        rId8: ['http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet', 'macrosheets/sheet1.xml'],
        rId9: ['http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', 'styles.xml'],
      },
      others: '<sheet name="Macro1" sheetId="8" r:id="rId8"/>',
    }));
    const file = await write(wb);
    expect(only(file, /macrosheet/)).to.include('dxfId="1"');
    expect(file.text('xl/styles.xml')).to.match(/<dxf><font><b\/><\/font><\/dxf><dxf><font><i\/>/);
  });

  it('with a lot of broken cells does not take minutes', async () => {
    const wb = await loadAll(parts => {
      replace(parts, 'xl/macrosheets/sheet1.xml', '<sheetData/>', `<sheetData>${'<c t="s" s="2"><v>3 <v>'.repeat(200000)}</sheetData>`);
    });
    const start = Date.now();
    await wb.xlsx.writeBuffer(MACROS);
    expect(Date.now() - start).to.be.below(5000);
  });
});

describe('a table of a file', function() {
  this.timeout(20000);

  it('keeps its number and those of its columns, for slicers use them', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Pivot').addTable({name: 'New', ref: 'H1', columns: [{name: 'x'}], rows: [[1]]});
    const file = await write(wb);
    const tables = byType(file, /\.table\+xml/).map(file.text);
    const own = tables.find(text => text.includes('name="Sales"'));
    expect(own).to.match(/<table [^>]*\bid="7"/);
    expect(own.match(/<tableColumn id="\d+"/g)).to.deep.equal([3, 4, 5, 6].map(id => `<tableColumn id="${id}"`));
    expect(new Set(tables.map(text => /<table [^>]*\bid="(\d+)"/.exec(text)[1])).size).to.equal(2);
  });

  it('takes its slicer with it', async () => {
    const wb = await loadAll();
    wb.getWorksheet('Data').removeTable('Sales');
    const file = await write(wb);
    expect(only(file, /slicerCache\+xml/)).to.include('Slicer_Region');
    expect(byType(file, /queryTable/)).to.deep.equal([]);
    expect(features(wb)).to.include('slicers');
  });

  // Excel repairs the file if one of these is not right
  describe('with a query', () => {
    const look = async (change, more) => {
      const wb = await loadAll(more);
      const sheet = wb.getWorksheet('Data');
      const table = sheet.getTable('Sales');
      await change(table, sheet, wb);
      const file = await write(wb);
      const own = byType(file, /\.table\+xml/).map(file.text).find(text => text.includes('name="Sales"')) || '';
      const columns = (own.match(/<tableColumn [^>]*>/g) || []).map(text =>
        ['id', 'uniqueName', 'queryTableFieldId'].map(name => (new RegExp(` ${name}="([^"]*)"`).exec(text) || [])[1]).join()
      );
      const queries = byType(file, /queryTable\+xml/).map(file.text);
      const [query = ''] = queries;
      const fields = (query.match(/<queryTableField [^>]*>/g) || []).map(text => {
        const [id, column] = ['id', 'tableColumnId'].map(name => new RegExp(` ${name}="(\\d+)"`).exec(text)[1]);
        return `${id}${text.includes('dataBound="0"') ? '-' : '+'}${column}`;
      });
      const names = (file.text('xl/workbook.xml').match(/<definedName name="ExternalData_1"[^>]*>[^<]*/g) || []).map(text =>
        text.replace(/^.*localSheetId="(\d+)".*>/, '$1 ').replace(/&apos;|\$/g, '')
      );
      return {wb, own, columns, query, queries, fields, names};
    };
    const FIELDS = ['1+3', '2+4', '3+5', '4-6'];

    it('is as it was, and has the name of its data', async () => {
      const {columns, fields, names, query} = await look(() => {});
      expect(columns).to.deep.equal(['3,3,1', '4,4,2', '5,5,3', '6,6,4']);
      expect(fields).to.deep.equal(FIELDS);
      expect(query).to.equal(everything()['xl/queryTables/queryTable1.xml'][0]);
      expect(names).to.deep.equal(['0 Data!A1:D4']);
    });

    it('gets new columns, that are not of the query', async () => {
      const add = at => table => {
        table.addColumn({name: 'New'}, [1, 2, 3], at);
        table.commit();
      };
      const end = await look(add());
      expect(end.columns[4]).to.equal('7,7,7');
      expect(end.fields).to.deep.equal([...FIELDS, '7-7']);
      expect(end.query).to.include(' nextId="8" unboundColumnsRight="1"').and.to.include('<queryTableFields count="5">');
      expect(end.names).to.deep.equal(['0 Data!A1:D4']);
      const start = await look(add(0));
      expect(start.columns[0]).to.equal('7,7,7');
      expect(start.fields).to.deep.equal(['7-7', ...FIELDS]);
      expect(start.query).to.include(' nextId="8" unboundColumnsLeft="1"');
      expect(start.names).to.deep.equal(['0 Data!B1:E4']);
      const middle = await look(add(1));
      expect(middle.fields).to.deep.equal(['1+3', '7-7', '2+4', '3+5', '4-6']);
      expect(middle.query).not.to.include('unboundColumns');
      expect(middle.names).to.deep.equal(['0 Data!A1:E4']);
    });

    it('loses columns, that do not come back with the next answer', async () => {
      const sorted = parts => replace(parts, 'xl/queryTables/queryTable1.xml', '</queryTableFields>',
        '</queryTableFields><queryTableDeletedFields count="1"><deletedField name="Old"/></queryTableDeletedFields><sortState ref="A2:C4"><sortCondition ref="B2:B4"/></sortState>');
      const {columns, fields, query, names} = await look(table => {
        table.removeColumns(1, 1);
        table.commit();
      }, sorted);
      expect(columns).to.deep.equal(['3,3,1', '5,5,3', '6,6,4']);
      expect(fields).to.deep.equal(['1+3', '3+5', '4-6']);
      expect(query).to.include(
        '</queryTableFields><queryTableDeletedFields count="2"><deletedField name="Old"/><deletedField name="Day"/></queryTableDeletedFields></queryTableRefresh>'
      );
      expect(names).to.deep.equal(['0 Data!A1:C4']);
    });

    it('has the name of its data if a program wrote none', async () => {
      const {names} = await look(() => {}, parts => {
        replace(parts, 'xl/workbook.xml', '<definedName name="ExternalData_1" localSheetId="0" hidden="1">Data!$A$1:$D$4</definedName>', '');
      });
      expect(names).to.deep.equal(['0 Data!A1:D4']);
    });

    it('has the name of its data where the data is', async () => {
      const rows = await look(table => {
        table.addRow(['x', new Date(), 1, 2]);
        table.commit();
      });
      expect(rows.names).to.deep.equal(['0 Data!A1:D5']);
      // the totals are not of the query
      const totals = await look(table => {
        table.totalsRow = true;
        table.commit();
      });
      expect(totals.own).to.include('ref="A1:D5"');
      expect(totals.names).to.deep.equal(['0 Data!A1:D4']);
      const other = await look((table, sheet) => (sheet.name = 'Other one'));
      expect(other.names).to.deep.equal(['0 Other one!A1:D4']);
    });

    it('is not connected without a column of the query', async () => {
      const {wb, own, columns, queries} = await look(table => {
        table.removeColumns(0, 3);
        table.commit();
      });
      expect(queries).to.deep.equal([]);
      expect(columns).to.deep.equal(['6,6,']);
      expect(own).not.to.include('tableType');
      expect(features(wb)).to.include('queryTables');
    });

    it('is another one in a copy of the sheet', async () => {
      const {queries, names} = await look((table, sheet, wb) => (wb.addWorksheet('Copy').model = {...sheet.model, name: 'Copy'}));
      expect(queries).to.have.length(2);
      expect(names).to.have.length(2);
      expect(names[1]).to.match(/ Copy!A1:D4$/);
    });

    it('gets names for its columns if a program wrote none', async () => {
      const {columns} = await look(() => {}, parts => {
        replace(parts, 'xl/tables/table1.xml', 'uniqueName="3" ', '');
        replace(parts, 'xl/tables/table1.xml', 'uniqueName="4"', 'uniqueName="3"');
      });
      expect(columns).to.deep.equal(['3,New3,1', '4,3,2', '5,5,3', '6,6,4']);
    });
  });
});

describe('the zip of a file with everything', () => {
  it('has each name once, and all in the list of types', async () => {
    const wb = await loadAll();
    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer(MACROS));
    expect(Object.keys(zip.files).filter(name => !/\.rels$|\/$/.test(name)).length).to.be.above(40);
    expect(byType(await write(wb), new RegExp(SHEET.replace(/\./g, '\\.'))).length).to.be.above(10);
  });
});

describe('sheets that are selected together', () => {
  const selected = file => file.sheets.filter(({part}) => / tabSelected="1"/.test(file.text(part))).map(({name}) => name);

  it('stay so if the one that opens first is one of them', async () => {
    const wb = await loadAll();
    expect(selected(await write(wb))).to.deep.equal(['Data', 'Pivot']);
    wb.views = [{...wb.views[0], activeTab: 0}];
    expect(selected(await write(wb))).to.deep.equal(['Data', 'Pivot']);
    wb.addWorksheet('New');
    wb.views = [{...wb.views[0], activeTab: 2}];
    expect(selected(await write(wb, {}))).to.deep.equal([]);
  });

  it('stay so in a file that is written, read and written again', async () => {
    const wb = await loadAll();
    wb.addWorksheet('New');
    const again = await load(await wb.xlsx.writeBuffer(MACROS));
    expect(again.getWorksheet('New').views).to.equal(null);
    expect(selected(await write(again))).to.deep.equal(['Data', 'Pivot']);
  });

  it('do not if the program says which one is', async () => {
    const wb = await loadAll();
    wb.addWorksheet('New', {views: [{tabSelected: true}]});
    expect(selected(await write(wb))).to.deep.equal(['New']);
  });

  it('do not take a copy with them', async () => {
    const wb = await loadAll();
    wb.addWorksheet('Copy').model = {...wb.getWorksheet('Data').model, name: 'Copy'};
    expect(selected(await write(wb))).to.deep.equal(['Data', 'Pivot']);
  });
});

describe('a picture in the header', () => {
  it('stays in a sheet without notes', async () => {
    const target = 'vmlDrawing1.vml';
    const vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="LH" style="width:20pt;height:20pt"/></xml>';
    const buffer = await patch(await fileOf([[1]]), {
      [SHEET1]: xml => xml.replace('</worksheet>', '<legacyDrawingHF r:id="rId1"/></worksheet>'),
      'xl/worksheets/_rels/sheet1.xml.rels': rels({rId1: ['vmlDrawing', `../drawings/${target}`]}),
      [`xl/drawings/${target}`]: vml,
      '[Content_Types].xml': xml =>
        xml.replace(/(<Types[^>]*>)/, '$1<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'),
    });
    const file = await write(await load(buffer), {});
    const text = sheetText(file, 'S');
    expect(text).to.include('<legacyDrawingHF r:id=');
    expect(text).not.to.include('<legacyDrawing ');
    expect(only(file, /vmlDrawing/)).to.include('id="LH"');
  });
});

describe('the theme of a file', function() {
  this.timeout(30000);
  const THEME = 'xl/theme/theme1.xml';
  const FILL = '<a:blipFill xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:blip r:embed="rId7"/><a:tile/></a:blipFill>';
  const withPicture = change => parts => {
    parts[THEME][0] = parts[THEME][0].replace(/(<a:bgFillStyleLst>)/, (_, start) => start + FILL);
    expect(parts[THEME][0]).to.include('rId7');
    parts['xl/theme/_rels/theme1.xml.rels'] = rels({rId7: ['image', '../media/paper.png']});
    parts['xl/media/paper.png'] = [Buffer.from('a paper'), 'image/png'];
    if (change) change(parts);
  };
  const pictureOf = file => {
    const own = file.names.find(name => /theme\/_rels/.test(name));
    if (!own) return undefined;
    const [, id, target] = /<Relationship Id="(\w+)"[^>]* Target="([^"]*)"/.exec(file.text(own));
    expect(file.text(THEME)).to.include(`r:embed="${id}"`);
    return file.text(target.replace('..', 'xl'));
  };

  it('keeps its pictures, once in the file', async () => {
    const wb = await loadAll(withPicture());
    const before = wb.model.media.length;
    wb.addImage({buffer: Buffer.from('another'), extension: 'png'});
    const file = await write(wb);
    expect(features(wb)).to.not.include('parts');
    expect(pictureOf(file)).to.equal('a paper');
    expect(file.names.filter(name => /xl\/media\//.test(name)).filter(name => file.text(name) === 'a paper')).to.have.length(1);
    expect(before).to.be.above(0);
    // and once more
    expect(pictureOf(await write(await load(await wb.xlsx.writeBuffer())))).to.equal('a paper');
  });

  it('has no pictures if it is another one, or if they are not there', async () => {
    const wb = await loadAll(withPicture());
    wb.clearThemes();
    expect(pictureOf(await write(wb))).to.equal(undefined);
    const damaged = await loadAll(withPicture(parts => delete parts['xl/media/paper.png']));
    expect(features(damaged)).to.include('parts');
  });
});
