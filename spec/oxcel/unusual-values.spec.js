// A file with an unusual but valid value in each attribute that oxcel reads: numbers with a fraction
// where the format has a `double`, and the limits. After load and write each of them is the same.
//
// lost.js leaves out what is written in another way. Here the formats of the cells, the fonts of the
// notes, the values and the pictures are compared too: a cell with the font that its number means.
const {PassThrough, Readable} = require('stream');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');
const x = require('./package');
const {pack, MAIN, REL, MS, SHEET, ROOT, ext, X14} = require('./everything');
const {load, write} = require('./kept');
const {lostOf} = require('./lost');
const {patch} = require('./files');

const ExcelJS = verquire('exceljs');
const {HEAD, PNG, rels} = x;

// -------------------------------------------------------------------------------------------
// the formats: [numFmt, font, fill, border, attributes and children of the xf]

const NO_FILL = '<patternFill patternType="none"/>';
const NO_BORDER = '<left/><right/><top/><bottom/><diagonal/>';
const FONT = '<sz val="11"/><name val="Calibri"/>';
const font = (inner, more = '') => ['', inner + more, NO_FILL, NO_BORDER, ''];
const fill = inner => ['', FONT, inner, NO_BORDER, ''];
const border = (inner, attributes = '') => ['', FONT, NO_FILL, inner, '', attributes];
const xf = inner => ['', FONT, NO_FILL, NO_BORDER, inner];
const alignment = attributes => xf(`<alignment ${attributes}/>`);

const FORMATS = {
  'the usual one': font(FONT),
  'a size with a half': font('<sz val="10.5"/><name val="Arial"/>'),
  'a size with a quarter': font('<sz val="8.25"/><name val="Arial"/>'),
  'the smallest size': font('<sz val="1"/><name val="Arial"/>'),
  'the largest size': font('<sz val="409.55"/><name val="Arial"/>'),
  'a font with the limits of its lists': font('<sz val="9.9"/><color theme="11" tint="-0.249977111117893"/><name val="Arial"/><family val="14"/><charset val="255"/>'),
  'a font without a family and for any language': font('<sz val="10"/><name val="Arial"/><family val="0"/><charset val="0"/>'),
  'a color of the palette': font('<sz val="10"/><color indexed="65"/><name val="Arial"/><family val="1"/><charset val="1"/>'),
  'a color with a small tint': fill('<patternFill patternType="solid"><fgColor theme="0" tint="-4.9989318521683403E-2"/><bgColor indexed="64"/></patternFill>'),
  'a color with a tint of 1': fill('<patternFill patternType="lightGrid"><fgColor rgb="00000000"/><bgColor theme="1" tint="1"/></patternFill>'),
  'the automatic colors': ['', '<sz val="10"/><color auto="1"/><name val="Arial"/>', '<patternFill patternType="gray0625"><fgColor auto="1"/><bgColor auto="1"/></patternFill>', '<left style="thin"><color auto="1"/></left><right/><top/><bottom/><diagonal/>', ''],
  'a tint of a color that is not of the theme': ['', '<sz val="10"/><color rgb="FF336699" tint="-0.25"/><name val="Arial"/>', '<patternFill patternType="solid"><fgColor indexed="10" tint="0.5"/></patternFill>', NO_BORDER, ''],
  'a gradient with a fraction': fill('<gradientFill degree="45.5"><stop position="0"><color rgb="FFFFFFFF"/></stop><stop position="0.3333"><color theme="4" tint="0.39997558519241921"/></stop><stop position="1"><color rgb="FF000000"/></stop></gradientFill>'),
  'a gradient that goes back': fill('<gradientFill degree="-0.25"><stop position="0"><color rgb="FFFFFFFF"/></stop><stop position="1"><color rgb="FF000000"/></stop></gradientFill>'),
  'a gradient from a place': fill('<gradientFill type="path" left="0.25" right="0.75" top="0.125" bottom="0.875"><stop position="0"><color rgb="FFFFFFFF"/></stop><stop position="1"><color rgb="FF000000"/></stop></gradientFill>'),
  'a border': border('<left style="hair"><color indexed="64"/></left><right style="slantDashDot"><color theme="9" tint="-0.5"/></right><top style="mediumDashDotDot"><color auto="1"/></top><bottom style="double"><color rgb="FF123456"/></bottom><diagonal style="thin"><color indexed="0"/></diagonal>', ' diagonalUp="1" diagonalDown="1"'),
  'a text that goes down': alignment('textRotation="180"'),
  'a text that goes a bit down': alignment('textRotation="91"'),
  'a text that goes a bit up': alignment('textRotation="1"'),
  'a text with letters below each other': alignment('textRotation="255"'),
  'the largest indent': alignment('horizontal="right" vertical="distributed" indent="250"'),
  'a reading order': alignment('horizontal="centerContinuous" vertical="justify" wrapText="1" shrinkToFit="1" readingOrder="2"'),
  'a cell that is not locked': xf('<protection locked="0" hidden="1"/>'),
  'a number format': ['[<=0.5]0.000E+00;[Red]-#,##0.00_);@', FONT, NO_FILL, NO_BORDER, ''],
};
const NAMES = Object.keys(FORMATS);

const listOf = (tag, items) => `<${tag}s count="${items.length}">${items.join('')}</${tag}s>`;
const xml = text => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
const formats = NAMES.map(name => FORMATS[name]);
const styles = `${HEAD}<styleSheet xmlns="${MAIN}">${listOf(
  'numFmt',
  formats.map(([code], i) => code && `<numFmt numFmtId="${200 + i}" formatCode="${xml(code)}"/>`).filter(Boolean)
)}${listOf('font', formats.map(([, inner]) => `<font>${inner}</font>`))}${listOf(
  'fill',
  [NO_FILL, '<patternFill patternType="gray125"/>', ...formats.map(([, , inner]) => inner)].map(inner => `<fill>${inner}</fill>`)
)}${listOf('border', formats.map(([, , , inner, , attributes = '']) => `<border${attributes}>${inner}</border>`))}<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>${listOf(
  'cellXf',
  formats.map(([code, , , , inner], i) => `<xf numFmtId="${code ? 200 + i : 0}" fontId="${i}" fillId="${i + 2}" borderId="${i}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1">${inner}</xf>`)
)}<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="2"><dxf><font><sz val="10.5"/><color theme="5" tint="0.59999389629810485"/></font><fill><gradientFill degree="22.5"><stop position="0"><color rgb="FFFFFFFF"/></stop><stop position="0.125"><color rgb="FF00FF00"/></stop></gradientFill></fill></dxf><dxf><font><b val="0"/><sz val="8.75"/></font></dxf></dxfs></styleSheet>`;

// -------------------------------------------------------------------------------------------
// the other parts

const NUMBERS = ['0.1', '-1E-307', '1.7976931348623157E+308', '4.9406564584124654E-324', '123456789012345680', '0.30000000000000004', '2958465.99999'];
const workbook = `${HEAD}<workbook ${ROOT}><workbookPr/><bookViews><workbookView xWindow="-120" yWindow="-32768" windowWidth="0" windowHeight="2147483647" tabRatio="1000" firstSheet="1" activeTab="1"/></bookViews><sheets><sheet name="Split" sheetId="65534" r:id="rId1"/><sheet name="Frozen" sheetId="7" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm.Print_Titles" localSheetId="1">Frozen!$A:$B,Frozen!$1:$2</definedName></definedNames><calcPr calcId="191029" iterate="1" iterateCount="32767" iterateDelta="1.0000000000000001E-5"/></workbook>`;
const conditions = [
  '<cfRule type="cellIs" dxfId="0" priority="2147483647" operator="between"><formula>-0.5</formula><formula>1E-3</formula></cfRule>',
  '<cfRule type="top10" dxfId="1" priority="1" percent="1" bottom="1" rank="100"/>',
  '<cfRule type="aboveAverage" dxfId="1" priority="2" aboveAverage="0" stdDev="3"/>',
  '<cfRule type="colorScale" priority="3"><colorScale><cfvo type="percentile" val="33.3333"/><cfvo type="num" val="-0.5"/><color theme="4" tint="-0.249977111117893"/><color rgb="FF63BE7B"/></colorScale></cfRule>',
  '<cfRule type="dataBar" priority="4"><dataBar minLength="5" maxLength="95" showValue="0"><cfvo type="percent" val="0.5"/><cfvo type="percent" val="99.5"/><color theme="4" tint="0.5"/></dataBar></cfRule>',
  '<cfRule type="iconSet" priority="5"><iconSet iconSet="5Quarters" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="12.5"/><cfvo type="percent" val="25.25"/><cfvo type="num" val="1.5" gte="0"/><cfvo type="percentile" val="99.9"/></iconSet></cfRule>',
];
const split = `${HEAD}<worksheet ${ROOT} xmlns:x14ac="${MS}/spreadsheetml/2009/9/ac"><sheetPr><tabColor theme="6" tint="-0.249977111117893"/><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr><sheetViews><sheetView zoomScale="10" zoomScaleNormal="400" zoomScaleSheetLayoutView="60" zoomScalePageLayoutView="55" workbookViewId="0"><pane xSplit="2145.5" ySplit="600.25" topLeftCell="C4" activePane="bottomRight"/><selection pane="bottomRight" activeCell="XFD1048576" sqref="XFD1048576"/></sheetView></sheetViews><sheetFormatPr baseColWidth="255" defaultColWidth="9.140625" defaultRowHeight="12.75" customHeight="1" outlineLevelRow="7" outlineLevelCol="7"/><cols><col min="1" max="1" width="0.140625" customWidth="1"/><col min="2" max="2" width="254.7109375" customWidth="1" outlineLevel="7"/><col min="16384" max="16384" width="8.7265625" customWidth="1"/></cols><sheetData>${NAMES.map(
  (name, i) =>
    `<row r="${i + 1}"${i === 1 ? ' ht="0.75" customHeight="1"' : ''}${i === 2 ? ' ht="409.5" customHeight="1" outlineLevel="7"' : ''}><c r="A${i + 1}" s="${i}"><v>${NUMBERS[i] || i}</v></c>${i ? '' : '<c r="B1" t="s"><v>0</v></c>'}</row>`
).join('')}</sheetData><sheetProtection algorithmName="SHA-512" hashValue="AA==" saltValue="AA==" spinCount="10000000" sheet="1"/><autoFilter ref="A1:B9"><filterColumn colId="0"><top10 percent="1" val="12.5" filterVal="0.375"/></filterColumn><filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="0.5"/><customFilter operator="lessThan" val="1E-3"/></customFilters></filterColumn></autoFilter>${conditions
  .map((rule, i) => `<conditionalFormatting sqref="A${i + 1}:A9">${rule}</conditionalFormatting>`)
  .join('')}<dataValidations count="2"><dataValidation type="decimal" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C1"><formula1>-0.125</formula1><formula2>1.5</formula2></dataValidation><dataValidation type="time" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C2"><formula1>0.25</formula1><formula2>0.75</formula2></dataValidation></dataValidations><pageMargins left="0" right="0.23622047244094491" top="49" bottom="0.01" header="0" footer="0.31496062992125984"/><pageSetup paperSize="118" scale="400" firstPageNumber="32767" fitToWidth="0" fitToHeight="32767" useFirstPageNumber="1" horizontalDpi="4294967292" verticalDpi="4294967295" copies="32767"/><rowBreaks count="1" manualBreakCount="1"><brk id="1048575" min="1" max="16383" man="1"/></rowBreaks><drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>${`<extLst>${ext(
  '{78C0D931-6437-407d-A8EE-F0AAD7539E65}',
  `<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${MS}/excel/2006/main"><x14:cfRule type="iconSet" priority="6" id="{33333333-CCCC-4CCC-8CCC-000000000001}"><x14:iconSet iconSet="3Stars" custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33.25</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>0.67</xm:f></x14:cfvo><x14:cfIcon iconSet="5Boxes" iconId="4"/><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Stars" iconId="2"/></x14:iconSet></x14:cfRule><xm:sqref>B2:B9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings>`,
  'x14',
  X14
)}</extLst>`}</worksheet>`;
const frozen = `${HEAD}<worksheet ${ROOT}><sheetViews><sheetView tabSelected="1" view="pageBreakPreview" zoomScale="85" zoomScaleNormal="55" workbookViewId="0"><pane xSplit="16383" ySplit="1048575" topLeftCell="XFD1048576" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="XFD1048576" sqref="XFD1048576"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15.75"/><sheetData><row r="1048576"><c r="XFD1048576"><v>-1.5</v></c></row></sheetData></worksheet>`;
const run = (size, text) => `<r><rPr><sz val="${size}"/><color theme="3" tint="0.499984740745262"/><rFont val="Arial"/><family val="2"/><charset val="238"/></rPr><t>${text}</t></r>`;
const strings = `${HEAD}<sst xmlns="${MAIN}" count="1" uniqueCount="1"><si>${run('10.5', 'half')}${run('7.25', 'quarter')}</si></sst>`;
const comments = `${HEAD}<comments xmlns="${MAIN}"><authors><author>Ana</author></authors><commentList><comment ref="A3" authorId="0"><text>${run('8.5', 'note')}</text></comment></commentList></comments>`;
const VML = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"';
const vml = `<xml ${VML}><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/><v:shape id="_x0000_s1025" type="#_x0000_t202" style='position:absolute;margin-left:60pt;margin-top:2pt;width:200.25pt;height:90.75pt;z-index:1;visibility:hidden' fillcolor="#ffffcc" o:insetmode="auto"><v:textbox><div style='text-align:left'></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 1, 2, 4, 15, 6, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>2</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>`;
// 1 is the smallest unit. These sizes are not whole numbers of pixels
const place = (col, colOff, row, rowOff) => `<xdr:col>${col}</xdr:col><xdr:colOff>${colOff}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${rowOff}</xdr:rowOff>`;
const crop = x.picture(2, 'rId1').replace('<a:stretch>', '<a:srcRect l="12345" t="1" r="99999" b="-50001"/><a:stretch>');
const drawing = x.drawing(
  `<xdr:oneCellAnchor><xdr:from>${place(4, 1, 5, 9524)}</xdr:from><xdr:ext cx="7" cy="1234567"/>${crop}<xdr:clientData/></xdr:oneCellAnchor><xdr:twoCellAnchor editAs="absolute"><xdr:from>${place(
    4,
    7,
    9,
    3
  )}</xdr:from><xdr:to>${place(5, 1, 10, 1)}</xdr:to>${x.picture(3, 'rId1')}<xdr:clientData/></xdr:twoCellAnchor>`
);
const REVISION = '2147483647';
const core = `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Ana</dc:creator><cp:revision>${REVISION}</cp:revision></cp:coreProperties>`;

const file = () =>
  pack({
    '_rels/.rels': rels({
      rId1: [`${REL}/officeDocument`, 'xl/workbook.xml'],
      rId2: ['http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml'],
    }),
    'docProps/core.xml': [core, 'application/vnd.openxmlformats-package.core-properties+xml'],
    'xl/workbook.xml': [workbook, `${SHEET}sheet.main+xml`],
    'xl/_rels/workbook.xml.rels': rels({
      rId1: ['sheet', 'worksheets/sheet1.xml'],
      rId2: ['sheet', 'worksheets/sheet2.xml'],
      rId3: [`${REL}/styles`, 'styles.xml'],
      rId4: [`${REL}/sharedStrings`, 'sharedStrings.xml'],
    }),
    'xl/styles.xml': [styles, `${SHEET}styles+xml`],
    'xl/sharedStrings.xml': [strings, `${SHEET}sharedStrings+xml`],
    'xl/worksheets/sheet1.xml': [split, `${SHEET}worksheet+xml`],
    'xl/worksheets/sheet2.xml': [frozen, `${SHEET}worksheet+xml`],
    'xl/worksheets/_rels/sheet1.xml.rels': rels({
      rId1: [`${REL}/drawing`, '../drawings/drawing1.xml'],
      rId2: [`${REL}/vmlDrawing`, '../drawings/vmlDrawing1.vml'],
      rId3: [`${REL}/comments`, '../comments1.xml'],
    }),
    'xl/comments1.xml': [comments, `${SHEET}comments+xml`],
    'xl/drawings/vmlDrawing1.vml': vml,
    'xl/drawings/drawing1.xml': [drawing, 'application/vnd.openxmlformats-officedocument.drawing+xml'],
    'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: [`${REL}/image`, '../media/image1.png']}),
    'xl/media/image1.png': PNG,
  });

// -------------------------------------------------------------------------------------------
// what a file says

const parse = text => {
  const root = {children: []};
  const stack = [root];
  const parser = new SaxesParser();
  parser.on('opentag', ({name, attributes}) => {
    const node = {name: name.replace(/^.*:/, ''), attributes: {...attributes}, children: [], text: ''};
    stack[stack.length - 1].children.push(node);
    stack.push(node);
  });
  parser.on('text', value => {
    const top = stack[stack.length - 1];
    if (top !== root) top.text += value;
  });
  parser.on('closetag', () => stack.pop());
  parser.write(text).close();
  return root.children[0];
};
const child = (node, name) => (node && node.children.find(item => item.name === name)) || {attributes: {}, children: []};
const all = (node, name) => node.children.reduce((list, item) => list.concat(item.name === name ? item : [], all(item, name)), []);
const isNumber = text => /^-?\d+(\.\d+)?(E[+-]?\d+)?$/i.test(text);
const plain = value => (isNumber(value) ? +value : value);
// `path attribute=value` of all in an element, in any order
const says = (node, path = '') =>
  [
    ...Object.keys(node.attributes).map(name => `${path}@${name}=${plain(node.attributes[name])}`),
    ...(node.text && node.text.trim() ? [`${path}#${plain(node.text)}`] : []),
    ...node.children.reduce((list, item) => list.concat(says(item, `${path}/${item.name}`)), []),
  ].sort();

const only = (output, pattern) => output.text(output.names.find(name => pattern.test(name)));
// {address: what the format of the cell is}
const formatsOf = (output, sheet) => {
  const root = parse(only(output, /styles\.xml$/));
  const of = (list, id, name) => says(child(root, list).children[id], name);
  const codes = {};
  all(root, 'numFmt').forEach(({attributes}) => (codes[attributes.numFmtId] = attributes.formatCode));
  const result = {};
  all(parse(sheet), 'c').forEach(({attributes: {r, s = 0}}) => {
    const format = child(root, 'cellXfs').children[s];
    const {numFmtId, fontId, fillId, borderId} = format.attributes;
    result[r] = [
      `code ${codes[numFmtId] || numFmtId}`,
      ...of('fonts', fontId, 'font'),
      ...of('fills', fillId, 'fill'),
      ...of('borders', borderId, 'border'),
      ...says(child(format, 'alignment'), 'alignment'),
      ...says(child(format, 'protection'), 'protection'),
    ];
  });
  return result;
};
const valuesOf = sheet => {
  const result = [];
  all(parse(sheet), 'c').forEach(({attributes, children}) => {
    const value = children.find(({name}) => name === 'v');
    if (value && attributes.t !== 's') result.push(`value of ${attributes.r} ${+value.text}`);
  });
  return result;
};
const sheetOf = (output, name) => output.text(output.sheets.find(sheet => sheet.name === name).part);

// What is not in the new file. lost.js knows the things that have no place here
const lost = (before, after) => {
  const list = [];
  const minus = (old, now, name) => {
    const rest = [...now];
    old.forEach(fact => {
      const at = rest.indexOf(fact);
      if (at < 0) list.push(`${name}: ${fact}`);
      else rest.splice(at, 1);
    });
  };
  ['Split', 'Frozen'].forEach(name => {
    const [old, now] = [before, after].map(output => sheetOf(output, name));
    const [oldFormats, newFormats] = [formatsOf(before, old), formatsOf(after, now)];
    Object.keys(oldFormats).forEach(address => {
      const kind = name === 'Split' && address.startsWith('A') ? NAMES[address.slice(1) - 1] : address;
      minus(oldFormats[address], newFormats[address], kind);
    });
    minus(valuesOf(old), valuesOf(now), name);
    const rows = sheet =>
      all(parse(sheet), 'row').reduce(
        (items, {attributes}) =>
          items.concat(['ht', 'outlineLevel'].map(key => `${key} of ${attributes.r} ${plain(attributes[key])}`)),
        []
      );
    minus(rows(old), rows(now), name);
  });
  const fonts = output => all(parse(only(output, /comments\d*\.xml$/)), 'rPr').reduce((items, node) => items.concat(says(node)), []);
  minus(fonts(before), fonts(after), 'note');
  const places = output =>
    parse(only(output, /drawing\d+\.xml$/)).children.reduce(
      (items, node, i) =>
        items.concat(...['from', 'to', 'ext'].map(name => says(child(node, name), `${i} ${name}`)), ...all(node, 'srcRect').map(item => says(item, `${i} crop`))),
      []
    );
  minus(places(before), places(after), 'picture');
  return list.concat(lostOf(before, after));
};

describe('an unusual value of an attribute', function() {
  this.timeout(60000);

  it('is the same after load and write', async () => {
    const buffer = await file();
    const wb = await load(buffer);
    expect(lost(await x.check(buffer), await write(wb))).to.deep.equal([]);
  });

  it('is the same after a change, and after the changed file is loaded and written', async () => {
    const buffer = await file();
    const before = await x.check(buffer);
    const wb = await load(buffer);
    const change = book => {
      const sheet = book.getWorksheet('Split');
      sheet.getCell('D30').value = 'new';
      sheet.getCell('D30').font = {name: 'Arial', size: 12.75};
      sheet.getRow(31).height = 20.25;
    };
    change(wb);
    wb.addWorksheet('New').getCell('A1').value = 1;
    const bytes = await wb.xlsx.writeBuffer();
    // the same workbook once more
    expect(lost(before, await write(wb))).to.deep.equal([]);
    expect(lost(before, await x.check(bytes))).to.deep.equal([]);
    const again = await load(bytes);
    change(again);
    const second = await again.xlsx.writeBuffer();
    expect(lost(before, await x.check(second))).to.deep.equal([]);
    const third = await load(second);
    expect(lost(before, await write(third))).to.deep.equal([]);
    expect(third.getWorksheet('Split').getCell('D30').font.size).to.equal(12.75);
    expect(third.getWorksheet('Split').getRow(31).height).to.equal(20.25);
  });

  it('is the same for the user', async () => {
    const buffer = await file();
    const wb = await load(buffer);
    const sheet = wb.getWorksheet('Split');
    const cellOf = name => sheet.getCell(NAMES.indexOf(name) + 1, 1);
    expect(cellOf('a size with a half').font).to.deep.equal({size: 10.5, name: 'Arial'});
    expect(cellOf('a gradient with a fraction').fill.degree).to.equal(45.5);
    expect(sheet.getCell('B1').value.richText.map(({font: {size}}) => size)).to.deep.equal([10.5, 7.25]);
    expect(sheet.getCell('A3').note.texts[0].font.size).to.equal(8.5);
    expect(sheet.conditionalFormattings[0].rules[0].style.font.size).to.equal(10.5);
    expect(sheet.views[0]).to.include({state: 'split', xSplit: 2145.5, ySplit: 600.25});

    const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {
      sharedStrings: 'cache',
      styles: 'cache',
      worksheets: 'emit',
    });
    const sizes = [];
    for await (const streamed of reader) {
      for await (const row of streamed) {
        if (streamed.name === 'Split' && row.number <= 2) {
          sizes.push((row.getCell(1).font || {}).size, ...((row.getCell(2).value || {}).richText || []).map(text => text.font.size));
          (row.getCell(2).value && row.getCell(2).value.richText || []).forEach(text => expect(text.font).to.include({charset: 238, family: 2}));
        }
      }
    }
    expect(sizes).to.deep.equal([undefined, 10.5, 7.25, 10.5]);
  });

  // the fonts of a text, as the ordinary read has them
  const FONTS = {
    'a color': '<color rgb="FFFF0000"/>',
    'a color with a tint': '<color rgb="FFFF0000" tint="0.25"/>',
    'a color of the theme': '<color theme="0"/>',
    'a darker color of the theme': '<color theme="4" tint="-0.249977111117893"/>',
    'the first color of the palette': '<color indexed="0"/>',
    'a color of the palette': '<color indexed="64" tint="-0.5"/>',
    'the automatic color': '<color auto="1"/>',
    'the first family and charset': '<rFont val="Arial"/><charset val="0"/><family val="0"/>',
    'the lines': '<strike/><u val="doubleAccounting"/>',
    'one line': '<b/><i/><u/>',
    'all of it': '<b/><i/><strike/><outline/><shadow/><condense/><extend/><u val="double"/><vertAlign val="superscript"/><sz val="9.5"/><color theme="1"/><rFont val="Calibri"/><family val="2"/><scheme val="minor"/>',
    'what is off': '<b val="0"/><u val="none"/>',
    nothing: '',
  };
  const read = async (buffer, method) => {
    if (method === 'load') return (await load(buffer)).getWorksheet('a').getCell('A1').value.richText;
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {sharedStrings: 'cache', styles: 'cache', worksheets: 'emit'});
    let value;
    for await (const sheet of reader) for await (const row of sheet) value = value || row.getCell(1).value.richText;
    return value;
  };
  const withText = async inner => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('a').getCell('A1').value = {richText: [{text: 'x'}]};
    return patch(Buffer.from(await wb.xlsx.writeBuffer()), {'xl/sharedStrings.xml': text => text.replace(/<si>.*<\/si>/, () => `<si>${inner}</si>`)});
  };

  Object.keys(FONTS).forEach(name => {
    ['', 'x:'].forEach(prefix => {
      it(`is the same in a stream, for a text with ${name}${prefix && ' and a prefix'}`, async () => {
        let buffer = await withText(`<r><t>first</t></r><r><rPr>${FONTS[name]}</rPr><t>second</t></r><r><rPr><sz val="8"/></rPr><t>third</t></r>`);
        if (prefix) {
          const change = text => text.replace(/<(\/?)(?=[a-z])/gi, `<$1${prefix}`).replace('xmlns=', 'xmlns:x=');
          buffer = await patch(buffer, {'xl/sharedStrings.xml': change});
        }
        const [first, second, third] = await read(buffer, 'load');
        const streamed = await read(buffer, 'stream');
        expect(streamed[0]).to.deep.equal({...first, font: null});
        expect(streamed[1].text).to.equal('second');
        // In a stream ExcelJS has null for a font without anything, and says nothing about no line
        if (second.font.underline === 'none') delete second.font.underline;
        expect(streamed[1].font || {}).to.deep.equal(second.font);
        expect(streamed[2]).to.deep.equal(third);

        // and what a stream gives is in a new file
        const wb = new ExcelJS.Workbook();
        wb.addWorksheet('a').getCell('A1').value = {richText: streamed};
        const again = await read(Buffer.from(await wb.xlsx.writeBuffer()), 'load');
        expect(again.map(part => part.font || {})).to.deep.equal([{}, second.font, third.font]);
      });
    });
  });

  it('has a color that takes the place of another one without the tint of that', async () => {
    const wb = new ExcelJS.Workbook();
    const sheet = wb.addWorksheet('a');
    [{theme: 4, tint: -0.5}, {indexed: 10, tint: 0.5}].forEach((color, i) => {
      sheet.getCell(i + 1, 1).value = 1;
      sheet.getCell(i + 1, 1).font = {color: {...color, argb: 'FFFF0000'}};
    });
    const again = await load(Buffer.from(await wb.xlsx.writeBuffer()));
    [1, 2].forEach(row => expect(again.getWorksheet('a').getCell(row, 1).font.color).to.deep.equal({argb: 'FFFF0000'}));
  });

  it('is the same in the format of a rule', async () => {
    const wb = new ExcelJS.Workbook();
    const color = {auto: true};
    const style = {font: {color, family: 0, charset: 0}, border: {top: {style: 'thin', color}}};
    wb.addWorksheet('a').addConditionalFormatting({ref: 'A1', rules: [{type: 'expression', formulae: ['TRUE'], priority: 1, style}]});
    const again = await load(Buffer.from(await wb.xlsx.writeBuffer()));
    expect(again.getWorksheet('a').conditionalFormattings[0].rules[0].style).to.deep.include(style);
  });

  it('gives a frozen pane an address if a row or column of it is not whole', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('A', {views: [{state: 'frozen', xSplit: 1.5, ySplit: 2.25}]});
    const [pane] = all(parse(sheetOf(await write(wb), 'A')), 'pane');
    expect(pane.attributes).to.include({xSplit: '1.5', ySplit: '2.25', topLeftCell: 'B3'});
  });
});

// =IF(A1="","",A1) has a text without characters as its result, and the file says so. For the user
// there is no result, as in ExcelJS
describe('a formula with an empty text as its result', function() {
  this.timeout(60000);

  const F = 'IF(A1=&quot;&quot;,&quot;&quot;,A1)';
  const cells = [
    `<c r="B1" t="str"><f>${F}</f><v></v></c>`,
    `<c r="B2" t="str"><f>${F}</f><v/></c>`,
    `<c r="B3" t="str" s="1"><f>${F}</f><v></v></c>`, // with the format of a date
    `<c r="B4" t="str"><f t="shared" ref="B4:B5" si="0">A4&amp;""</f><v></v></c>`,
    '<c r="B5" t="str"><f t="shared" si="0"/><v></v></c>',
    '<c r="B6" t="str"><f t="array" ref="B6">A6:A6&amp;""</f><v></v></c>',
    `<c r="B7" t="str"><f>${F}</f><v></v></c>`, // with a link
  ];
  const others = [
    `<c r="B8"><f>${F}</f></c>`,
    `<c r="B9"><f>${F}</f><v></v></c>`,
    `<c r="B10" t="str"><f>${F}</f></c>`,
    `<c r="B11" t="str"><f>${F}</f><v> </v></c>`,
    '<c r="B12"><f>A12*2</f><v>0</v></c>',
  ];
  const buffer = async () => {
    const parts = await x.build({sheets: [{name: 'A'}]});
    const zip = await JSZip.loadAsync(parts);
    const name = 'xl/worksheets/sheet1.xml';
    const rows = [...cells, ...others].map((cell, i) => `<row r="${i + 1}">${cell}</row>`).join('');
    const sheet = (await zip.file(name).async('string'))
      .replace(/<sheetData>.*<\/sheetData>/, () => `<sheetData>${rows}</sheetData><hyperlinks><hyperlink ref="B7" location="A!A1"/></hyperlinks>`);
    zip.file(name, sheet);
    zip.file('xl/styles.xml', styles.replace(/numFmtId="0" fontId="1"/, 'numFmtId="14" fontId="1"'));
    zip.file('xl/_rels/workbook.xml.rels', (await zip.file('xl/_rels/workbook.xml.rels').async('string')).replace('</Relationships>', `<Relationship Id="rId50" Type="${REL}/styles" Target="styles.xml"/></Relationships>`));
    zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml').async('string')).replace('</Types>', `<Override PartName="/xl/styles.xml" ContentType="${SHEET}styles+xml"/></Types>`));
    return zip.generateAsync({type: 'nodebuffer'});
  };
  // the addresses of the cells with t="str" and an empty <v>
  const emptyOf = (output, name = 'A') =>
    all(parse(sheetOf(output, name)), 'c')
      .filter(({attributes, children}) => attributes.t === 'str' && children.some(node => node.name === 'v' && !node.text))
      .map(({attributes}) => attributes.r);
  const EMPTY = ['B1', 'B2', 'B3', 'B4', 'B5', 'B6', 'B7'];

  it('has it in the new file too', async () => {
    const wb = await load(await buffer());
    const first = await write(wb);
    expect(emptyOf(first)).to.deep.equal(EMPTY);
    expect(emptyOf(await write(wb))).to.deep.equal(EMPTY);
    expect(sheetOf(first, 'A')).to.include('<c r="B11" t="str"><f>').and.include('<v xml:space="preserve"> </v>');
    const again = await load(await wb.xlsx.writeBuffer());
    expect(emptyOf(await write(again))).to.deep.equal(EMPTY);
  });

  it('has no result for the user, and looking at it changes nothing', async () => {
    const wb = await load(await buffer());
    const sheet = wb.getWorksheet('A');
    ['B1', 'B2', 'B3', 'B8', 'B9', 'B10'].forEach(address => {
      const cell = sheet.getCell(address);
      expect(cell.value, address).to.deep.equal({formula: 'IF(A1="","",A1)'});
      expect(Object.getOwnPropertySymbols(cell.value)).to.deep.equal([]);
      expect([cell.result, cell.text, cell.type, cell.effectiveType]).to.deep.equal([undefined, '', 6, 0]);
    });
    expect(sheet.getCell('B4').value).to.deep.equal({formula: 'A4&""', shareType: 'shared', ref: 'B4:B5'});
    sheet.getCell('B1').font = {bold: true};
    expect(emptyOf(await write(wb))).to.deep.equal(EMPTY);
  });

  it('does not have it after a change of the formula or the result', async () => {
    const wb = await load(await buffer());
    const sheet = wb.getWorksheet('A');
    sheet.getCell('B1').value = {formula: 'A1'};
    sheet.getCell('B2').value = {formula: 'IF(A1="","",A1)', result: 3};
    sheet.getCell('B3').value = 'text';
    expect(emptyOf(await write(wb))).to.deep.equal(['B4', 'B5', 'B6', 'B7']);
  });

  it('has it after rows come above, but not if the cells of the formula go away', async () => {
    const move = async (moveFormulas, change) => {
      const wb = await load(await buffer());
      wb.moveFormulas = moveFormulas;
      const sheet = wb.getWorksheet('A');
      // a cell and not only a value
      expect(sheet.getCell('B2').text).to.equal('');
      change(sheet);
      return emptyOf(await write(wb));
    };
    const down = EMPTY.map(address => `B${+address.slice(1) + 1}`);
    expect(await move(false, sheet => sheet.insertRow(1, []))).to.deep.equal(down);
    expect(await move(true, sheet => sheet.insertRow(1, []))).to.deep.equal(down);
    // The formulas that were in B2, B3 and B7 were about A1. That of B4 and those after it are not
    expect(await move(true, sheet => sheet.spliceRows(1, 1))).to.deep.equal(['B3', 'B4', 'B5']);
  });

  it('is an empty text when the file is streamed, and in the file that a stream writes', async () => {
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([await buffer()]), {styles: 'cache', worksheets: 'emit'});
    const chunks = [];
    const stream = new PassThrough();
    stream.on('data', chunk => chunks.push(chunk));
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    const sheet = writer.addWorksheet('A');
    for await (const streamed of reader) {
      for await (const row of streamed) {
        if (row.number > 3) break;
        expect(row.getCell(2).value).to.deep.equal({formula: 'IF(A1="","",A1)', result: ''});
        sheet.getCell(row.number, 2).value = row.getCell(2).value;
      }
    }
    await writer.commit();
    expect(emptyOf(await x.check(Buffer.concat(chunks)))).to.deep.equal(['B1', 'B2', 'B3']);
  });
});
