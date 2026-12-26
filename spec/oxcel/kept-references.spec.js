// All that is kept from a file and names a cell goes with that cell: the cells of controls and shapes, sparklines,
// charts, the source of a pivot table... It is so with the name of the sheet before it, and without one: then it is
// about the sheet that it is in
const fs = require('fs');
const path = require('path');
const {loadAll, load, write, replace} = require('./kept');
const {ext, MS, REL, SHEET, X15, XM} = require('./everything');
const {rels, anchor, shape, group, chart, types} = require('./package');

const {engine} = verquire('engine');

const read = name => fs.readFileSync(path.join(__dirname, 'data/xls', name));
const allOf = (text, pattern) => [...(text || '').matchAll(pattern)].map(([, value]) => value.replace(/&apos;/g, '\''));

// a picture of cells, that Excel calls a camera
const camera = cells =>
  `<a:extLst><a:ext uri="{84589F7E-364E-4C9E-8A38-B11213B215E9}"><a14:cameraTool xmlns:a14="${MS}/drawing/2010/main" cellRange="${cells}" spid="_x0000_s1040"/></a:ext></a:extLst>`;

// the file with everything, and in it all the ways to name a cell. The places with $B$2 only are of a sheet that
// no test changes
const withReferences = parts => {
  const inDrawing = (name, content) => replace(parts, name, '</xdr:wsDr>', `${content}</xdr:wsDr>`);
  replace(parts, 'xl/ctrlProps/ctrlProp1.xml', 'fmlaLink="Data!$C$2"', 'fmlaLink="$C$2" fmlaRange="Data!$A$2:$A$4" fmlaTxbx="$C$3" fmlaGroup="Pivot!$B$2"');
  replace(
    parts,
    'xl/drawings/vmlDrawing1.vml',
    '<x:TextHAlign>',
    '<x:FmlaLink>$C$2</x:FmlaLink><x:FmlaRange>Data!$A$2:$A$4</x:FmlaRange><x:FmlaTxbx>$C$3</x:FmlaTxbx><x:FmlaGroup>Pivot!$B$2</x:FmlaGroup><x:FmlaPict>$A$2:$C$3</x:FmlaPict><x:TextHAlign>'
  );
  const sheet = 'xl/worksheets/sheet1.xml';
  replace(parts, sheet, '<controlPr defaultSize="0" autoLine="0"', '<controlPr defaultSize="0" autoLine="0" linkedCell="$C$3" listFillRange="Data!$A$2:$A$4"');
  replace(parts, sheet, '<xm:f>Data!A3:C3</xm:f>', '<xm:f>A3:C3</xm:f>');
  const sheetExt = ext('{F7C9EE02-42E1-4005-9D12-6889AFFD525C}', `<x15:webExtensions xmlns:xm="${XM}"><x15:webExtension appRef="{1}"><xm:f>$A$2:$C$3</xm:f></x15:webExtension></x15:webExtensions>`, 'x15', X15);
  replace(parts, sheet, '</extLst></worksheet>', `${sheetExt}</extLst></worksheet>`);
  inDrawing(
    'xl/drawings/drawing1.xml',
    anchor([14, 1], shape(20, 'One', '10', {textlink: '$C$2'})) +
      anchor([14, 9], group(21, shape(22, 'Two', '20', {textlink: 'Data!$C$3', more: camera('$A$2:$C$3')})))
  );
  inDrawing('xl/drawings/drawing2.xml', anchor([14, 1], shape(20, 'One', '10', {textlink: 'Data!$C$2'}) + shape(21, 'Two', 'North', {textlink: '$B$2'})).replace('</xdr:sp><xdr:sp', '</xdr:sp><xdr:clientData/></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp'));
  // a chart of the other sheet, with a shape in it
  parts['xl/charts/chart1.xml'] = [
    chart({
      inner: {
        before: '<c:pivotSource><c:name>[Book1.xlsm]Pivot!PivotTable1</c:name><c:fmtId val="0"/></c:pivotSource>',
        after: '<c:userShapes r:id="rId1"/>',
      },
    }),
    types.chart,
  ];
  parts['xl/charts/_rels/chart1.xml.rels'] = rels({rId1: ['chartShapes', '../drawings/drawing3.xml']});
  parts['xl/drawings/drawing3.xml'] = [
    '<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"><cdr:relSizeAnchor><cdr:from><cdr:x>0</cdr:x><cdr:y>0</cdr:y></cdr:from><cdr:to><cdr:x>1</cdr:x><cdr:y>1</cdr:y></cdr:to><cdr:sp macro="" textlink="Data!$C$3"/></cdr:relSizeAnchor></c:userShapes>',
    types.chartShapes,
  ];
  // the cell of a query, and one of an XML map
  replace(parts, 'xl/connections.xml', '</connection>', '<parameters count="1"><parameter name="From" parameterType="cell" refreshOnChange="1" cell="Data!$C$3"/></parameters></connection>');
  replace(parts, 'xl/worksheets/_rels/sheet1.xml.rels', '</Relationships>', `<Relationship Id="rId30" Type="${REL}/tableSingleCells" Target="../tables/tableSingleCells1.xml"/></Relationships>`);
  parts['xl/tables/tableSingleCells1.xml'] = [
    `<singleXmlCells xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${['C2', 'C3']
      .map((cell, i) => `<singleXmlCell id="${i + 20}" r="${cell}" connectionId="0"><xmlCellPr id="1" uniqueName="${cell}"><xmlPr mapId="1" xpath="/a/${cell}" xmlDataType="string"/></xmlCellPr></singleXmlCell>`)
      .join('')}</singleXmlCells>`,
    `${SHEET}tableSingleCells+xml`,
  ];
  replace(
    parts,
    'xl/workbook.xml',
    '<definedName name="Slicer_Region">',
    '<definedName name="Rate">Data!$C$3</definedName><definedName name="Slicer_Region">'
  );
};

const referencesOf = async workbook => {
  const file = await write(workbook);
  const partsOf = pattern => file.names.filter(name => pattern.test(name)).map(name => file.text(name)).join('');
  const links = / (?:textlink|cellRange)="([^"]+)"/g;
  const [data, pivot] = file.sheets;
  const sheet = file.text(data.part);
  return {
    control: allOf(partsOf(/ctrlProp\d+\.xml$/), / fmla\w+="([^"]*)"/g),
    vml: allOf(partsOf(/\.vml$/), /<x:Fmla(?!Macro)\w+>([^<]*)/g),
    activeX: allOf(sheet, / (?:linkedCell|listFillRange)="([^"]*)"/g),
    shapes: allOf(file.text(file.drawingOf(data.name)), links),
    otherShapes: allOf(file.text(file.drawingOf(pivot.name)), links),
    shapeInChart: allOf(partsOf(/drawings\/drawing\d+\.xml$/), /<cdr:sp [^>]*?textlink="([^"]*)"/g),
    chart: allOf(partsOf(/charts\/chart\d+\.xml$/), /<c:f>([^<]*)/g),
    sparklines: allOf(sheet, /<x14:sparkline><xm:f>([^<]*)/g),
    extension: allOf(sheet, /<x15:webExtension [^>]*><xm:f>([^<]*)/g),
    validations: allOf(sheet, /<formula1>([^<]*)/g),
    pivot: allOf(partsOf(/pivotCacheDefinition\d+\.xml$/), /<worksheetSource [^>]*?ref="([^"]*)"/g),
    query: allOf(partsOf(/connections\.xml$/), / cell="([^"]*)"/g),
    mapped: allOf(partsOf(/SingleCells\d*\.xml$/), / r="([^"]*)"/g),
    names: allOf(file.text('xl/workbook.xml'), /<definedName name="(?:ExternalData_1|Rate)"[^>]*>([^<]*)/g),
    macros: allOf(sheet, / macro="([^"]*)"/g).concat(allOf(partsOf(/\.vml$/), /<x:FmlaMacro>([^<]*)/g)),
    slicers: file.names.filter(name => /slicerCaches\/|timelineCaches\//.test(name)).length,
  };
};

const START = {
  control: ['$C$2', 'Data!$A$2:$A$4', '$C$3', 'Pivot!$B$2'],
  vml: ['$C$2', 'Data!$A$2:$A$4', '$C$3', 'Pivot!$B$2', '$A$2:$C$3'],
  activeX: ['$C$3', 'Data!$A$2:$A$4'],
  shapes: ['$C$2', 'Data!$C$3', '$A$2:$C$3'],
  otherShapes: ['Data!$C$2', '$B$2'],
  shapeInChart: ['Data!$C$3'],
  chart: ['Data!$B$1', 'Data!$A$2:$A$4', 'Data!$B$2:$B$4'],
  sparklines: ['Data!A2:C2', 'A3:C3'],
  extension: ['$A$2:$C$3'],
  validations: ['1', 'Pivot!$A$1:$A$3'],
  pivot: ['A1:D4'],
  query: ['Data!$C$3'],
  mapped: ['C2', 'C3'],
  names: ['Data!$A$1:$D$4', 'Data!$C$3'],
  macros: ['[0]!Hello', '[0]!Hello'],
  slicers: 3,
};

// START with the cells of the sheet `Data` in another place. What is only a place goes away with its cell
const after = (places, more) => {
  const move = text => {
    if (/^Pivot!|^\$B\$2$|^\[/.test(text)) return text;
    const [, sheet, cells] = /^(Data!)?(.*)$/.exec(text);
    return `${sheet || ''}${cells in places ? places[cells] : cells}`;
  };
  const all = Object.entries(START).map(([key, list]) => [key, Array.isArray(list) ? list.map(move) : list]);
  return {...Object.fromEntries(all), ...more};
};

describe('a cell that something of a file names', function() {
  this.timeout(20000);

  const CHANGES = {
    'a new row': [
      worksheet => worksheet.insertRow(3, []),
      {
        $C$3: '$C$4',
        '$A$2:$A$4': '$A$2:$A$5',
        '$B$2:$B$4': '$B$2:$B$5',
        '$A$2:$C$3': '$A$2:$C$4',
        'A3:C3': 'A4:C4',
        'A1:D4': 'A1:D5',
        '$A$1:$D$4': '$A$1:$D$5',
        C3: 'C4',
      },
    ],
    'a new column': [
      worksheet => worksheet.spliceColumns(2, 0, []),
      {
        $C$2: '$D$2',
        $C$3: '$D$3',
        $B$1: '$C$1',
        '$B$2:$B$4': '$C$2:$C$4',
        '$A$2:$C$3': '$A$2:$D$3',
        'A2:C2': 'A2:D2',
        'A3:C3': 'A3:D3',
        'A1:D4': 'A1:E4',
        '$A$1:$D$4': '$A$1:$E$4',
        C2: 'D2',
        C3: 'D3',
      },
    ],
    'a row above, a column before and a new name': [
      worksheet => {
        worksheet.insertRow(1, []);
        worksheet.spliceColumns(1, 0, []);
        worksheet.name = 'It\'s new';
      },
      {
        $C$2: '$D$3',
        $C$3: '$D$4',
        $B$1: '$C$2',
        '$A$2:$A$4': '$B$3:$B$5',
        '$B$2:$B$4': '$C$3:$C$5',
        '$A$2:$C$3': '$B$3:$D$4',
        'A2:C2': 'B3:D3',
        'A3:C3': 'B4:D4',
        'A1:D4': 'B2:E5',
        '$A$1:$D$4': '$B$2:$E$5',
        C2: 'D3',
        C3: 'D4',
      },
      // a name keeps the sheet that it says, as in ExcelJS
      {names: ['Data!$B$2:$E$5', 'Data!$D$4']},
    ],
    'its row that goes away': [
      worksheet => worksheet.spliceRows(3, 1),
      {
        $C$3: '#REF!',
        '$A$2:$A$4': '$A$2:$A$3',
        '$B$2:$B$4': '$B$2:$B$3',
        '$A$2:$C$3': '$A$2:$C$2',
        'A1:D4': 'A1:D3',
        '$A$1:$D$4': '$A$1:$D$3',
      },
      // a sparkline and a name without a cell go away too
      {sparklines: ['Data!A2:C2'], mapped: ['C2'], names: ['Data!$A$1:$D$3']},
    ],
    'its column that goes away': [
      worksheet => worksheet.spliceColumns(3, 1),
      {
        $C$2: '#REF!',
        $C$3: '#REF!',
        '$A$2:$C$3': '$A$2:$B$3',
        'A2:C2': 'A2:B2',
        'A3:C3': 'A3:B3',
        'A1:D4': 'A1:C4',
        '$A$1:$D$4': '$A$1:$C$4',
      },
      // the part with the mapped cells is not there, and one slicer and one validation were for that column
      {mapped: [], names: ['Data!$A$1:$C$4'], slicers: 2, validations: ['Pivot!$A$1:$A$3']},
    ],
  };

  it('is there at the start', async () => {
    expect(await referencesOf(await loadAll(withReferences))).to.deep.equal(START);
  });

  Object.keys(CHANGES).forEach(name => {
    it(`goes with ${name}`, async () => {
      const [change, places, more] = CHANGES[name];
      const workbook = await loadAll(withReferences);
      const worksheet = workbook.getWorksheet('Data');
      change(worksheet);
      const {names, ...moved} = after(places, more);
      const sheet = worksheet.name === 'Data' ? 'Data!' : '\'It\'\'s new\'!';
      const expected = {...JSON.parse(JSON.stringify(moved).replace(/Data!/g, () => sheet)), names};
      // a second file is the same
      expect(await referencesOf(workbook)).to.deep.equal(expected);
      expect(await referencesOf(workbook)).to.deep.equal(expected);
    });
  });

  it('stays if only empty cells move, and if another sheet changes', async () => {
    const ways = [
      workbook => workbook.getWorksheet('Data').spliceRows(2, 3),
      workbook => workbook.getWorksheet('Data').spliceRows(3, 1, ['x', 1, 2, 3]),
      workbook => workbook.addWorksheet('More').insertRow(1, ['x']),
    ];
    for (const way of ways) {
      // eslint-disable-next-line no-await-in-loop
      const workbook = await loadAll(withReferences);
      way(workbook);
      // eslint-disable-next-line no-await-in-loop
      const {names: _, ...now} = await referencesOf(workbook);
      const {names: __, ...start} = START;
      expect(now, `${way}`).to.deep.equal(start);
    }
  });

  it('is that of the copy in a copy of the sheet', async () => {
    const workbook = await loadAll(withReferences);
    const worksheet = workbook.getWorksheet('Data');
    const copy = workbook.addWorksheet('Copy');
    copy.model = {...worksheet.model, name: 'Copy', id: copy.id, tables: []};
    copy.insertRow(3, []);
    const file = await write(workbook);
    const linksOf = name => allOf(file.text(file.drawingOf(name)), / textlink="([^"]+)"/g);
    expect(linksOf('Data')).to.deep.equal(['$C$2', 'Data!$C$3']);
    expect(linksOf('Copy')).to.deep.equal(['$C$2', '\'Copy\'!$C$4']);
  });

  it('of a control of a dialog sheet goes with its sheet too', async () => {
    const workbook = await loadAll(parts => {
      replace(parts, 'xl/dialogsheets/sheet1.xml', '</dialogsheet>', '<legacyDrawing r:id="rId1"/></dialogsheet>');
      parts['xl/dialogsheets/_rels/sheet1.xml.rels'] = rels({rId1: [`${REL}/vmlDrawing`, '../drawings/vmlDrawing9.vml']});
      parts['xl/drawings/vmlDrawing9.vml'] =
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s5121"><x:ClientData ObjectType="Checkbox"><x:FmlaMacro>[0]!Hello</x:FmlaMacro><x:FmlaLink>Data!$C$3</x:FmlaLink><x:FmlaRange>$C$3</x:FmlaRange></x:ClientData></v:shape></xml>';
    });
    const worksheet = workbook.getWorksheet('Data');
    worksheet.insertRow(3, []);
    worksheet.name = 'New';
    const file = await write(workbook);
    const [text] = file.names.filter(name => /\.vml$/.test(name)).map(name => file.text(name)).filter(xml => /_s5121/.test(xml));
    // that without a sheet is about no sheet with cells
    expect(allOf(text, /<x:Fmla\w+>([^<]*)/g)).to.deep.equal(['[0]!Hello', '\'New\'!$C$4', '$C$3']);
  });

  it('of a pivot table that is gone does not make Excel read other cells', async () => {
    const cacheOf = async (change, ref = 'ref="A1:D4"') => {
      const workbook = await loadAll(parts => replace(parts, 'xl/pivotCache/pivotCacheDefinition1.xml', 'ref="A1:D4"', ref));
      const worksheet = workbook.getWorksheet('Data');
      for (let row = 1; row <= 9; row++) worksheet.getCell(row, 16).value = row;
      change(worksheet);
      const file = await write(workbook);
      const text = file.text(file.names.find(name => /pivotCacheDefinition\d+\.xml$/.test(name)));
      return [/<worksheetSource [^>]*?ref="([^"]*)"/.exec(text)[1], / refreshOnLoad="1"/.test(text)];
    };
    expect(await cacheOf(() => {})).to.deep.equal(['A1:D4', false]);
    expect(await cacheOf(worksheet => worksheet.spliceColumns(1, 4))).to.deep.equal(['A1:D4', false]);
    expect(await cacheOf(worksheet => worksheet.spliceRows(1, 4))).to.deep.equal(['A1:D4', false]);
    // with some of it left, and with whole columns, that oxcel does not read
    expect(await cacheOf(worksheet => worksheet.spliceRows(3, 1))).to.deep.equal(['A1:D3', true]);
    expect(await cacheOf(worksheet => worksheet.spliceRows(3, 1), 'ref="A:D"')).to.deep.equal(['A:D', true]);
  });

  it('is not what only looks like one', async () => {
    const formulas = [
      ['IF($C$3="Wow! $C$3",$C$3,"it\'s")', 'IF($C$4="Wow! $C$3",$C$4,"it\'s")'],
      ['[1]Data!$C$3', '[1]Data!$C$3'],
      ['\'[1]Data\'!$C$3', '\'[1]Data\'!$C$3'],
      ['SUM(Data:Pivot!$C$3)', 'SUM(Data:Pivot!$C$3)'],
      ['C3_total+LOG10($C$3)+Sales[C3]', 'C3_total+LOG10($C$4)+Sales[C3]'],
      ['OFFSET(data!C3,0,0,3:3)', 'OFFSET(data!C4,0,0,4:4)'],
      ['C:C', 'C:C'],
      ['3:1048576', '4:1048576'],
    ];
    const encode = text => text.replace(/"/g, '&quot;').replace(/'/g, '&apos;');
    for (const [before, now] of formulas) {
      // eslint-disable-next-line no-await-in-loop
      const workbook = await loadAll(parts => replace(parts, 'xl/ctrlProps/ctrlProp1.xml', 'Data!$C$2', encode(before)));
      workbook.getWorksheet('Data').insertRow(3, []);
      // eslint-disable-next-line no-await-in-loop
      const file = await write(workbook);
      const [name] = file.names.filter(one => /ctrlProp\d/.test(one));
      const [found] = allOf(file.text(name), / fmlaLink="([^"]*)"/g);
      expect(found.replace(/&quot;/g, '"')).to.equal(now);
    }
  });
});

describe('the cell of a form control', function() {
  this.timeout(20000);

  const cellsOf = async workbook => {
    const file = await write(workbook, {});
    const all = pattern => file.names.filter(name => pattern.test(name)).map(name => file.text(name)).join('');
    const sort = list => list.sort();
    return {
      does: sort(allOf(all(/ctrlProp\d+\.xml$/), / fmla(?:Link|Range)="([^"]*)"/g)),
      says: sort(allOf(all(/\.vml$/), /<x:Fmla(?:Link|Range)>\s*([^<\s]*)/g)),
    };
  };
  const both = list => ({does: [...list].sort(), says: [...list].sort()});
  const LIST = ['$A$1', '$A$2', '$A$3', '$A$4', '$A$5', '$A$6', '$D$1:$D$6', '$D$1:$D$6', 'Other!$B$2'];

  ['controls.xlsx', 'controls.xls'].forEach(name =>
    it(`of ${name} goes with the rows and columns`, async function() {
      if (/xls$/.test(name) && !(engine && engine.name === 'rust')) this.skip();
      const open = () => load(read(name));
      expect(await cellsOf(await open())).to.deep.equal(both(LIST));

      const one = await open();
      const [controls, other] = one.worksheets;
      // something for the rows to push
      controls.getCell('A20').value = 'end';
      other.getCell('D20').value = 'end';
      controls.insertRow(3, []);
      controls.spliceColumns(1, 0, []);
      other.insertRow(1, []);
      const moved = ['$B$1', '$B$2', '$B$4', '$B$5', '$B$6', '$B$7', '$E$1:$E$7', '$E$1:$E$7', 'Other!$B$3'];
      expect(await cellsOf(one)).to.deep.equal(both(moved));

      const two = await open();
      two.worksheets[0].getCell('A20').value = 'end';
      two.worksheets[1].getCell('D20').value = 'end';
      two.worksheets[0].spliceRows(3, 2);
      two.worksheets[1].spliceColumns(2, 1);
      const lost = ['$A$1', '$A$2', '#REF!', '#REF!', '$A$3', '$A$4', '$D$1:$D$4', '$D$1:$D$4', 'Other!#REF!'];
      expect(await cellsOf(two)).to.deep.equal(both(lost));
    })
  );
});
