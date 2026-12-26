// A file with all that Excel can put in one and that oxcel does not model, made from XML that is
// written here. `everything()` gives the parts, and `pack(parts)` makes the file.
const JSZip = require('jszip');
const x = require('./package');

const theme1 = verquire('xlsx/xml/theme1');

const {HEAD, PNG, rels, drawing, anchor, chart, chartFrame, frame, picture, shape} = x;
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const MS = 'http://schemas.microsoft.com/office';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const X14 = `${MS}/spreadsheetml/2009/9/main`;
const X15 = `${MS}/spreadsheetml/2010/11/main`;
const XM = `${MS}/excel/2006/main`;
const ROOT = `xmlns="${MAIN}" xmlns:r="${REL}"`;
const OFFICE = 'application/vnd.openxmlformats-officedocument.';
const SHEET = `${OFFICE}spreadsheetml.`;
const EXCEL = 'application/vnd.ms-excel.';

const ext = (uri, content, prefix = 'x14', space = X14) => `<ext uri="${uri}" xmlns:${prefix}="${space}">${content}</ext>`;
const alternate = (requires, space, choice, fallback = '') =>
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="${requires}" xmlns:${requires}="${space}">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;

const THREAD = '{11111111-AAAA-4AAA-8AAA-000000000001}';
const ANA = '{22222222-BBBB-4BBB-8BBB-000000000001}';

// ---------------------------------------------------------------------------------------------
// the sheet with the data

// a text with its reading, a formula with as many results as it needs, and a picture in a cell
const unusual = {
  1: '<c r="L2" ph="1" t="s"><v>1</v></c><c r="M2" t="str" cm="1"><f t="array" ref="M2:M3">_xlfn.UNIQUE(A2:A4)</f><v>North</v></c><c r="N2" t="e" vm="1"><v>#VALUE!</v></c>',
  2: '<c r="M3" t="str"><v>South</v></c>',
};
const strings = `${HEAD}<sst xmlns="${MAIN}" count="1" uniqueCount="2"><si/><si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1" type="noConversion"/></si></sst>`;
const cells = [
  ['Region', 'Day', 'Total', 'Double'],
  ['North', 45000, 10, 20],
  ['South', 45001, 30, 60],
  ['North', 45002, 20, 40],
]
  .map((row, r) => {
    const items = row.map((value, c) => {
      const address = `${'ABCD'[c]}${r + 1}`;
      if (typeof value === 'string') return `<c r="${address}" t="str"><v>${value}</v></c>`;
      if (c === 3) return `<c r="${address}"><f>Sales[[#This Row],[Total]]*2</f><v>${value}</v></c>`;
      return `<c r="${address}" s="${c === 1 ? 1 : 0}"><v>${value}</v></c>`;
    });
    return `<row r="${r + 1}"${r === 1 ? ' thickBot="1" ph="1"' : ''}>${items.join('')}${unusual[r] || ''}</row>`;
  })
  .join('');

const sparklines = ext(
  '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}',
  `<x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup type="column" displayEmptyCellsAs="gap" high="1"><x14:colorSeries theme="4" tint="-0.5"/><x14:sparklines><x14:sparkline><xm:f>Data!A2:C2</xm:f><xm:sqref>F2</xm:sqref></x14:sparkline><x14:sparkline><xm:f>Data!A3:C3</xm:f><xm:sqref>F3</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups>`
);
const conditional14 = ext(
  '{78C0D931-6437-407d-A8EE-F0AAD7539E65}',
  `<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="expression" priority="7" id="{33333333-CCCC-4CCC-8CCC-000000000001}"><xm:f>Pivot!$A$1&gt;C2</xm:f><x14:dxf><font><b/><color rgb="FFFF0000"/></font></x14:dxf></x14:cfRule><xm:sqref>C2:C4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings>`
);
const validation14 = ext(
  '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}',
  `<x14:dataValidations xmlns:xm="${XM}" count="1"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1"><x14:formula1><xm:f>Pivot!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>H2</xm:sqref></x14:dataValidation></x14:dataValidations>`
);
const ignored14 = ext('{01252117-D84E-4E92-8308-4BE1C098FCBB}', `<x14:ignoredErrors xmlns:xm="${XM}"><x14:ignoredError listDataValidation="1"><xm:sqref>H2</xm:sqref></x14:ignoredError></x14:ignoredErrors>`);
const tableSlicers = ext('{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}', '<x14:slicerList><x14:slicer r:id="rId7"/></x14:slicerList>', 'x15', X15).replace(
  ' xmlns:x15',
  ` xmlns:x14="${X14}" xmlns:x15`
);

const controlXml = alternate(
  'x14',
  X14,
  `<controls>${alternate(
    'x14',
    X14,
    '<control shapeId="1026" r:id="rId4" name="Button 1"><controlPr defaultSize="0" print="0" autoFill="0" autoPict="0" macro="[0]!Hello"><anchor moveWithCells="1"><from><xdr:col xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">8</xdr:col><xdr:colOff xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">0</xdr:colOff><xdr:row xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">1</xdr:row><xdr:rowOff xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">0</xdr:rowOff></from><to><xdr:col xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">9</xdr:col><xdr:colOff xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">0</xdr:colOff><xdr:row xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">3</xdr:row><xdr:rowOff xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">0</xdr:rowOff></to></anchor></controlPr></control>'
  )}${alternate(
    'x14',
    X14,
    '<control shapeId="1027" r:id="rId5" name="CommandButton1"><controlPr defaultSize="0" autoLine="0" r:id="rId6"><anchor moveWithCells="1"/></controlPr></control>',
    '<control shapeId="1027" r:id="rId5" name="CommandButton1"/>'
  )}</controls>`
);

const data = `${HEAD}<worksheet ${ROOT} xmlns:mc="${MC}" mc:Ignorable="x14ac xr" xmlns:x14ac="${MS}/spreadsheetml/2009/9/ac" xmlns:xr="${MS}/spreadsheetml/2014/revision" xr:uid="{00000000-0001-0000-0000-000000000000}"><sheetPr codeName="Sheet1" filterMode="1" enableFormatConditionsCalculation="0"><tabColor rgb="FFFF0000"/><outlinePr summaryBelow="0"/></sheetPr><dimension ref="A1:N4"/><sheetViews><sheetView showFormulas="1" showZeros="0" tabSelected="1" zoomScalePageLayoutView="80" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection activeCell="B1" sqref="B1:C1"/><selection pane="bottomLeft" activeCell="A2" sqref="A2:B3"/></sheetView></sheetViews><sheetFormatPr baseColWidth="12" defaultRowHeight="15" zeroHeight="1" thickBottom="1" x14ac:dyDescent="0.25"/><cols><col min="1" max="1" width="12.5" customWidth="1" phonetic="1"/></cols><sheetData>${cells}</sheetData><sheetCalcPr fullCalcOnLoad="1"/><sheetProtection sheet="1" objects="1" scenarios="1" algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000"/><protectedRanges><protectedRange sqref="A2:B4" name="Range1" algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000"/></protectedRanges><scenarios current="0" sqref="C2"><scenario name="High" locked="1" count="1" user="Ana"><inputCells r="C2" val="99"/></scenario></scenarios><autoFilter ref="J1:K4"><filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn></autoFilter><sortState ref="J2:K4"><sortCondition descending="1" ref="J2:J4"/></sortState><dataConsolidate function="average"><dataRefs count="1"><dataRef ref="A1:B4" sheet="Data"/></dataRefs></dataConsolidate><customSheetViews><customSheetView guid="{44444444-DDDD-4DDD-8DDD-000000000001}" scale="80"><selection activeCell="B2" sqref="B2"/><pageMargins left="1" right="1" top="1" bottom="1" header="0.5" footer="0.5"/><pageSetup orientation="landscape" r:id="rId8"/></customSheetView></customSheetViews><phoneticPr fontId="1" type="noConversion"/><conditionalFormatting sqref="A2:A4"><cfRule type="cellIs" dxfId="1" priority="1" operator="equal"><formula>"North"</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" allowBlank="1" showErrorMessage="1" sqref="C2"><formula1>1</formula1><formula2>100</formula2></dataValidation></dataValidations><printOptions gridLines="1" gridLinesSet="0"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" horizontalDpi="600" verticalDpi="600" r:id="rId8"/><headerFooter scaleWithDoc="0" alignWithMargins="0"><oddHeader>&amp;L&amp;G</oddHeader></headerFooter><colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks><customProperties><customPr name="own" r:id="rId14"/></customProperties><cellWatches><cellWatch r="C2"/></cellWatches><ignoredErrors><ignoredError sqref="A2:A4" numberStoredAsText="1"/></ignoredErrors><drawing r:id="rId1"/><legacyDrawing r:id="rId2"/><legacyDrawingHF r:id="rId3"/>${controlXml}<webPublishItems count="1"><webPublishItem id="1" divId="Book_1" sourceType="sheet" destinationFile="C:\\page.htm"/></webPublishItems><tableParts count="1"><tablePart r:id="rId9"/></tableParts><extLst>${conditional14}${validation14}${sparklines}${ignored14}${tableSlicers}</extLst></worksheet>`;

const table = `${HEAD}<table xmlns="${MAIN}" id="7" name="Sales" displayName="Sales" ref="A1:D4" tableType="queryTable" totalsRowShown="0" headerRowDxfId="0" comment="All the sales"><autoFilter ref="A1:D4"><filterColumn colId="0"><filters><filter val="North"/></filters></filterColumn></autoFilter><sortState ref="A2:D4"><sortCondition ref="C2:C4"/></sortState><tableColumns count="4"><tableColumn id="3" uniqueName="3" name="Region" queryTableFieldId="1" dataDxfId="1"/><tableColumn id="4" uniqueName="4" name="Day" queryTableFieldId="2"/><tableColumn id="5" uniqueName="5" name="Total" queryTableFieldId="3"/><tableColumn id="6" uniqueName="6" name="Double" queryTableFieldId="4"><calculatedColumnFormula>Sales[[#This Row],[Total]]*2</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="Mine" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/><extLst>${ext(
  '{504A1905-F514-4f6f-8877-14C23A59335A}',
  '<x14:table altText="Sales" altTextSummary="All of them"/>'
)}</extLst></table>`;

const queryTable = `${HEAD}<queryTable xmlns="${MAIN}" name="ExternalData_1" connectionId="1" autoFormatId="16"><queryTableRefresh nextId="7"><queryTableFields count="4"><queryTableField id="1" name="Region" tableColumnId="3"/><queryTableField id="2" name="Day" tableColumnId="4"/><queryTableField id="3" name="Total" tableColumnId="5"/><queryTableField id="4" dataBound="0" fillFormulas="1" tableColumnId="6"/></queryTableFields></queryTableRefresh></queryTable>`;

const comments = `${HEAD}<comments xmlns="${MAIN}" xmlns:mc="${MC}" mc:Ignorable="xr" xmlns:xr="${MS}/spreadsheetml/2014/revision"><authors><author>Ana</author><author>tc=${THREAD}</author></authors><commentList><comment ref="A2" authorId="0" shapeId="0"><text><r><rPr><b/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t>Ana: see this</t></r></text></comment><comment ref="A3" authorId="1" shapeId="0" xr:uid="${THREAD}"><text><r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr><t>[Threaded comment] Why?</t></r></text></comment></commentList></comments>`;
const threads = `${HEAD}<ThreadedComments xmlns="${MS}/spreadsheetml/2018/threadedcomments"><threadedComment ref="A3" dT="2026-01-02T03:04:05.00" personId="${ANA}" id="${THREAD}"><text>Why?</text></threadedComment><threadedComment ref="A3" dT="2026-01-02T03:05:05.00" personId="${ANA}" id="{11111111-AAAA-4AAA-8AAA-000000000002}" parentId="${THREAD}"><text>Because</text></threadedComment></ThreadedComments>`;
const persons = `${HEAD}<personList xmlns="${MS}/spreadsheetml/2018/threadedcomments"><person displayName="Ana" id="${ANA}" userId="S::ana@example.com::1" providerId="AD"/></personList>`;

const VML = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"';
const note = (id, row, column) =>
  `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style='position:absolute;margin-left:60pt;margin-top:2pt;width:200pt;height:90pt;z-index:1;visibility:hidden' fillcolor="#ffffcc" o:insetmode="auto"><v:fill color2="#ffffcc"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 1, 2, 4, 15, 6, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${column}</x:Column></x:ClientData></v:shape>`;
const vml = `<xml ${VML}><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype><v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${note(
  1025,
  1,
  0
)}<v:shape id="_x0000_s1026" type="#_x0000_t201" style='position:absolute;margin-left:400pt;margin-top:15pt;width:60pt;height:30pt;z-index:2' o:button="t" fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto"><v:fill color2="buttonFace [67]" o:detectmouseclick="t"/><o:lock v:ext="edit" rotation="t"/><v:textbox style='mso-direction-alt:auto' o:singleclick="f"><div style='text-align:center'><font face="Calibri" size="220" color="#000000">Go</font></div></v:textbox><x:ClientData ObjectType="Button"><x:Anchor>8, 0, 1, 0, 9, 0, 3, 0</x:Anchor><x:PrintObject>False</x:PrintObject><x:AutoFill>False</x:AutoFill><x:FmlaMacro>[0]!Hello</x:FmlaMacro><x:TextHAlign>Center</x:TextHAlign></x:ClientData></v:shape><v:shape id="_x0000_s1027" type="#_x0000_t75" style='position:absolute;margin-left:400pt;margin-top:60pt;width:60pt;height:30pt;z-index:3' o:insetmode="auto"><v:imagedata o:relid="rId1" o:title=""/><x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>8, 0, 4, 0, 9, 0, 6, 0</x:Anchor><x:CF>Pict</x:CF><x:AutoPict/><x:MapOCX/></x:ClientData></v:shape>${note(
  1028,
  2,
  0
)}</xml>`;
const vmlHeader = `<xml ${VML}><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="2"/></o:shapelayout><v:shape id="LH" o:spid="_x0000_s2049" type="#_x0000_t75" style='position:absolute;margin-left:0;margin-top:0;width:20pt;height:20pt;z-index:1'><v:imagedata o:relid="rId1" o:title="logo"/><o:lock v:ext="edit" rotation="t"/></v:shape></xml>`;

const compat = spid => `<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt xmlns:a14="${MS}/drawing/2010/main" spid="_x0000_s${spid}"/></a:ext></a:extLst>`;
const A14 = `${MS}/drawing/2010/main`;
const slicerFrame = (id, name) =>
  alternate('a14', A14, frame(id, name, `${MS}/drawing/2010/slicer`, `<sle:slicer xmlns:sle="${MS}/drawing/2010/slicer" name="${name}"/>`), shape(0, '', 'Slicer'));
const timelineFrame = (id, name) =>
  alternate('tsle', `${MS}/drawing/2012/timeslicer`, frame(id, name, `${MS}/drawing/2012/timeslicer`, `<tsle:timeslicer name="${name}"/>`), shape(0, '', 'Timeline'));
const controlAnchor = (id, at) => alternate('a14', A14, anchor(at, shape(id, `Button ${id}`, 'Go', {macro: '[0]!Hello', more: compat(id)})));

const crop = picture(2, 'rId1')
  .replace('name="Picture 2"', 'name="Logo" descr="The logo of the company"')
  .replace('<a:stretch>', '<a:srcRect l="10000" r="5000"/><a:stretch>');

const slicer = (name, cache, caption) => `${HEAD}<slicers xmlns="${X14}"><slicer name="${name}" cache="${cache}" caption="${caption}" rowHeight="241300"/></slicers>`;

// ---------------------------------------------------------------------------------------------
// the sheet with the pivot table

const pivotSheet = `${HEAD}<worksheet ${ROOT}><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1" s="4" t="str"><v>Region</v></c><c r="B1" t="str"><v>Sum</v></c></row><row r="2"><c r="A2" t="str"><v>North</v></c><c r="B2"><v>30</v></c></row><row r="3"><c r="A3" t="str"><v>South</v></c><c r="B3"><v>30</v></c></row></sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><drawing r:id="rId2"/><extLst>${ext(
  '{A8765BA9-456A-4dab-B4F3-ACF838C121DE}',
  '<x14:slicerList><x14:slicer r:id="rId3"/></x14:slicerList>'
)}${ext('{7E03D99C-DC04-49d9-9315-930204A7B6E9}', '<x15:timelineRefs><x15:timelineRef r:id="rId4"/></x15:timelineRefs>', 'x15', X15)}</extLst></worksheet>`;
const pivotTable = `${HEAD}<pivotTableDefinition xmlns="${MAIN}" name="PivotTable1" cacheId="4" applyNumberFormats="0" dataCaption="Values" updatedVersion="6" createdVersion="6" indent="0" outline="1" chartFormat="1"><location ref="A1:B3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="4"><pivotField axis="axisRow" showAll="0"><items count="2"><item x="0"/><item x="1"/></items></pivotField><pivotField numFmtId="14" showAll="0"/><pivotField dataField="1" showAll="0"/><pivotField showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="2"><i><x/></i><i><x v="1"/></i></rowItems><colItems count="1"><i/></colItems><dataFields count="1"><dataField name="Sum" fld="2" baseField="0" baseItem="0"/></dataFields><formats count="1"><format dxfId="2"><pivotArea outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"/></format></formats><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1"/></pivotTableDefinition>`;
const pivotCache = `${HEAD}<pivotCacheDefinition ${ROOT} r:id="rId1" refreshedBy="Ana" refreshedDate="46000" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="3"><cacheSource type="worksheet"><worksheetSource ref="A1:D4" sheet="Data"/></cacheSource><cacheFields count="4"><cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="North"/><s v="South"/></sharedItems></cacheField><cacheField name="Day" numFmtId="14"><sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="2023-03-15T00:00:00" maxDate="2023-03-18T00:00:00"/></cacheField><cacheField name="Total" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="10" maxValue="30"/></cacheField><cacheField name="Double" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="20" maxValue="60"/></cacheField></cacheFields><extLst>${ext(
  '{725AE2AE-9491-48be-B2B4-4EB974FC3084}',
  '<x14:pivotCacheDefinition pivotCacheId="99"/>'
)}</extLst></pivotCacheDefinition>`;
const pivotRecords = `${HEAD}<pivotCacheRecords ${ROOT} count="3"><r><x v="0"/><d v="2023-03-15T00:00:00"/><n v="10"/><n v="20"/></r><r><x v="1"/><d v="2023-03-16T00:00:00"/><n v="30"/><n v="60"/></r><r><x v="0"/><d v="2023-03-17T00:00:00"/><n v="20"/><n v="40"/></r></pivotCacheRecords>`;
const slicerCache = `${HEAD}<slicerCacheDefinition xmlns="${X14}" name="Slicer_Region" sourceName="Region"><pivotTables><pivotTable tabId="2" name="PivotTable1"/></pivotTables><data><tabular pivotCacheId="99"><items count="2"><i x="0" s="1"/><i x="1" s="1"/></items></tabular></data></slicerCacheDefinition>`;
const tableSlicerCache = `${HEAD}<slicerCacheDefinition xmlns="${X14}" name="Slicer_Total" sourceName="Total"><extLst><x:ext xmlns:x="${MAIN}" uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="${X15}"><x15:tableSlicerCache tableId="7" column="5"/></x:ext></extLst></slicerCacheDefinition>`;
const timelineCache = `${HEAD}<timelineCacheDefinition xmlns="${X15}" name="NativeTimeline_Day" sourceName="Day"><pivotTables><pivotTable tabId="2" name="PivotTable1"/></pivotTables><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="99" filterType="unknown"/></timelineCacheDefinition>`;
const timeline = `${HEAD}<timelines xmlns="${X15}"><timeline name="Day" cache="NativeTimeline_Day" caption="Day" level="2" selectionLevel="2"/></timelines>`;

// ---------------------------------------------------------------------------------------------
// the workbook

const workbook = `${HEAD}<workbook ${ROOT} xmlns:mc="${MC}" mc:Ignorable="x15 xr" xmlns:x15="${X15}" xmlns:xr="${MS}/spreadsheetml/2014/revision"><fileVersion appName="xl" lastEdited="7" lowestEdited="6" rupBuild="26026" codeName="{55555555-EEEE-4EEE-8EEE-000000000001}"/><fileSharing readOnlyRecommended="1" userName="Ana"/><workbookPr codeName="ThisWorkbook" showInkAnnotation="0" autoCompressPictures="0" defaultThemeVersion="166925"/><workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="aGFzaA==" workbookSaltValue="c2FsdA==" workbookSpinCount="100000" lockStructure="1"/><bookViews><workbookView showHorizontalScroll="0" xWindow="10" yWindow="20" windowWidth="20000" windowHeight="9000" tabRatio="800" activeTab="1"/></bookViews><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Pivot" sheetId="2" r:id="rId2"/><sheet name="Macro1" sheetId="3" state="hidden" r:id="rId3"/><sheet name="Dialog1" sheetId="4" r:id="rId4"/></sheets><functionGroups builtInGroupCount="17"/><definedNames><definedName name="ExternalData_1" localSheetId="0" hidden="1">Data!$A$1:$D$4</definedName><definedName name="Slicer_Region">#N/A</definedName></definedNames><calcPr calcId="191029" iterate="1" iterateCount="50" fullPrecision="0"/><oleSize ref="A1:D4"/><customWorkbookViews><customWorkbookView name="Print" guid="{44444444-DDDD-4DDD-8DDD-000000000001}" maximized="1" windowWidth="1000" windowHeight="500" activeSheetId="1"/></customWorkbookViews><pivotCaches><pivotCache cacheId="4" r:id="rId8"/></pivotCaches><webPublishing codePage="1252"/><extLst>${ext(
  '{BBE1A952-AA13-448e-AADC-164F8A28A991}',
  '<x14:slicerCaches><x14:slicerCache r:id="rId9"/></x14:slicerCaches>'
)}${ext('{46BE6895-7355-4a93-B00E-2C351335B9C9}', `<x15:slicerCaches xmlns:x14="${X14}"><x14:slicerCache r:id="rId10"/></x15:slicerCaches>`, 'x15', X15)}${ext(
  '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}',
  '<x15:timelineCacheRefs><x15:timelineCacheRef r:id="rId11"/></x15:timelineCacheRefs>',
  'x15',
  X15
)}${ext('{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}', '<x15:dataModel><x15:modelTables><x15:modelTable id="Sales" name="Sales" connection="Mine"/></x15:modelTables></x15:dataModel>', 'x15', X15)}</extLst></workbook>`;

const styles = `${HEAD}<styleSheet xmlns="${MAIN}" xmlns:mc="${MC}" mc:Ignorable="x14ac" xmlns:x14ac="${MS}/spreadsheetml/2009/9/ac"><fonts count="2"><font><sz val="10"/><name val="Arial"/><family val="2"/></font><font><b/><sz val="15"/><color theme="3"/><name val="Arial"/><family val="2"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyNumberFormat="0" applyFill="0" applyAlignment="0" applyProtection="0"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" applyNumberFormat="0" applyBorder="0" applyAlignment="0" applyProtection="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" quotePrefix="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" pivotButton="1"/></cellXfs><cellStyles count="3"><cellStyle name="Heading 1" xfId="1" builtinId="16"/><cellStyle name="Mine" xfId="2" customBuiltin="1"/><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="4"><dxf><font><b/></font></dxf><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf><dxf><numFmt numFmtId="3" formatCode="#,##0"/></dxf><dxf><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill></dxf></dxfs><tableStyles count="1" defaultTableStyle="Mine" defaultPivotStyle="PivotStyleLight16"><tableStyle name="Mine" pivot="0" count="1"><tableStyleElement type="wholeTable" dxfId="3"/></tableStyle></tableStyles><colors><mruColors><color rgb="FF123456"/></mruColors></colors><extLst>${ext(
  '{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}',
  '<x14:slicerStyles defaultSlicerStyle="SlicerStyleDark1"/>'
)}</extLst></styleSheet>`;

const metadata = `${HEAD}<metadata xmlns="${MAIN}" xmlns:xda="${MS}/spreadsheetml/2017/dynamicarray" xmlns:xlrd="${MS}/spreadsheetml/2017/richdata"><metadataTypes count="2"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" cellMeta="1"/><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata><valueMetadata count="1"><bk><rc t="2" v="0"/></bk></valueMetadata></metadata>`;
const rich = (type, name, content) => [`${HEAD}<${type} xmlns="${MS}/spreadsheetml/2017/richdata" xmlns:r="${REL}">${content}</${type}>`, `${EXCEL}${name}+xml`];

const special = (tag, more = '') => `${HEAD}<${tag} ${ROOT}><sheetData/>${more}</${tag}>`;

const everything = () => ({
  '_rels/.rels': rels({
    rId1: [`${REL}/officeDocument`, 'xl/workbook.xml'],
    rId2: [`${PACKAGE}/relationships/metadata/core-properties`, 'docProps/core.xml'],
    rId3: [`${REL}/extended-properties`, 'docProps/app.xml'],
    rId4: [`${REL}/custom-properties`, 'docProps/custom.xml'],
    rId5: [`${PACKAGE}/relationships/metadata/thumbnail`, 'docProps/thumbnail.png'],
    rId6: [`${MS}/2007/relationships/ui/extensibility`, 'customUI/customUI14.xml'],
    rId7: [`${PACKAGE}/relationships/digital-signature/origin`, '_xmlsignatures/origin.sigs'],
  }),
  '_xmlsignatures/origin.sigs': [Buffer.from('sigs'), 'application/vnd.openxmlformats-package.digital-signature-origin'],
  '_xmlsignatures/_rels/origin.sigs.rels': rels({rId1: [`${PACKAGE}/relationships/digital-signature/signature`, 'sig1.xml']}),
  '_xmlsignatures/sig1.xml': ['<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>', 'application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml'],
  'customUI/customUI14.xml': `<customUI xmlns="${MS}/2009/07/customui"><ribbon><tabs><tab id="a" label="Mine"><group id="g"><button id="b" onAction="Hello" image="logo"/></group></tab></tabs></ribbon></customUI>`,
  'customUI/_rels/customUI14.xml.rels': rels({logo: ['image', 'images/logo.png']}),
  'customUI/images/logo.png': Buffer.concat([PNG, Buffer.from('ribbon')]),
  'docProps/core.xml': [
    `${HEAD}<cp:coreProperties xmlns:cp="${PACKAGE}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>All</dc:title><dc:creator>Ana</dc:creator><dc:identifier>42</dc:identifier><cp:lastModifiedBy>Ana</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-02T00:00:00Z</dcterms:modified><cp:version>3</cp:version></cp:coreProperties>`,
    'application/vnd.openxmlformats-package.core-properties+xml',
  ],
  'docProps/app.xml': [
    `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Template>Mine.xltx</Template><TotalTime>12</TotalTime><Application>Microsoft Excel</Application><DocSecurity>2</DocSecurity><Manager>Bia</Manager><Company>Mine</Company><HyperlinkBase>https://example.com/</HyperlinkBase><AppVersion>16.0300</AppVersion></Properties>`,
    `${OFFICE}extended-properties+xml`,
  ],
  'docProps/custom.xml': [
    `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Project"><vt:lpwstr>oxcel</vt:lpwstr></property></Properties>`,
    `${OFFICE}custom-properties+xml`,
  ],
  'docProps/thumbnail.png': Buffer.concat([PNG, Buffer.from('thumbnail')]),
  'xl/workbook.xml': [workbook, x.types.xlsm],
  'xl/_rels/workbook.xml.rels': rels({
    rId1: ['sheet', 'worksheets/sheet1.xml'],
    rId2: ['sheet', 'worksheets/sheet2.xml'],
    rId3: [`${MS}/2006/relationships/xlMacrosheet`, 'macrosheets/sheet1.xml'],
    rId4: [`${REL}/dialogsheet`, 'dialogsheets/sheet1.xml'],
    rId5: [`${REL}/theme`, 'theme/theme1.xml'],
    rId6: [`${REL}/styles`, 'styles.xml'],
    rId7: [`${MS}/2006/relationships/vbaProject`, 'vbaProject.bin'],
    rId8: [`${REL}/pivotCacheDefinition`, 'pivotCache/pivotCacheDefinition1.xml'],
    rId9: [`${MS}/2007/relationships/slicerCache`, 'slicerCaches/slicerCache1.xml'],
    rId10: [`${MS}/2007/relationships/slicerCache`, 'slicerCaches/slicerCache2.xml'],
    rId11: [`${MS}/2011/relationships/timelineCache`, 'timelineCaches/timelineCache1.xml'],
    rId12: [`${REL}/connections`, 'connections.xml'],
    rId13: [`${REL}/customXml`, '../customXml/item1.xml'],
    rId14: [`${MS}/2017/10/relationships/person`, 'persons/person.xml'],
    rId15: [`${REL}/powerPivotData`, 'model/item.data'],
    rId21: [`${REL}/sharedStrings`, 'sharedStrings.xml'],
    rId16: [`${REL}/calcChain`, 'calcChain.xml'],
    rId17: [`${REL}/sheetMetadata`, 'metadata.xml'],
    rId18: [`${MS}/2017/06/relationships/rdRichValue`, 'richData/rdrichvalue.xml'],
    rId19: [`${MS}/2017/06/relationships/rdRichValueStructure`, 'richData/rdrichvaluestructure.xml'],
    rId20: [`${MS}/2022/10/relationships/richValueRel`, 'richData/richValueRel.xml'],
  }),
  'xl/worksheets/sheet1.xml': [data, `${SHEET}worksheet+xml`],
  'xl/worksheets/_rels/sheet1.xml.rels': rels({
    rId1: ['drawing', '../drawings/drawing1.xml'],
    rId2: [`${REL}/vmlDrawing`, '../drawings/vmlDrawing1.vml'],
    rId3: [`${REL}/vmlDrawing`, '../drawings/vmlDrawing2.vml'],
    rId4: [`${REL}/ctrlProp`, '../ctrlProps/ctrlProp1.xml'],
    rId5: [`${REL}/control`, '../activeX/activeX1.xml'],
    rId6: ['image', '../media/image2.emf'],
    rId7: [`${MS}/2007/relationships/slicer`, '../slicers/slicer2.xml'],
    rId8: [`${REL}/printerSettings`, '../printerSettings/printerSettings1.bin'],
    rId9: [`${REL}/table`, '../tables/table1.xml'],
    rId10: [`${REL}/comments`, '../comments1.xml'],
    rId11: [`${MS}/2017/10/relationships/threadedComment`, '../threadedComments/threadedComment1.xml'],
    rId14: [`${REL}/customProperty`, '../customProperty1.bin'],
  }),
  'xl/worksheets/sheet2.xml': [pivotSheet, `${SHEET}worksheet+xml`],
  'xl/worksheets/_rels/sheet2.xml.rels': rels({
    rId1: [`${REL}/pivotTable`, '../pivotTables/pivotTable1.xml'],
    rId2: ['drawing', '../drawings/drawing2.xml'],
    rId3: [`${MS}/2007/relationships/slicer`, '../slicers/slicer1.xml'],
    rId4: [`${MS}/2011/relationships/timeline`, '../timelines/timeline1.xml'],
  }),
  'xl/macrosheets/sheet1.xml': [special('xm:macrosheet', '').replace('xmlns:r', `xmlns:xm="${XM}" xmlns:r`), `${EXCEL}macrosheet+xml`],
  'xl/dialogsheets/sheet1.xml': [`${HEAD}<dialogsheet ${ROOT}><sheetViews><sheetView workbookViewId="0"/></sheetViews></dialogsheet>`, `${SHEET}dialogsheet+xml`],
  'xl/theme/theme1.xml': [theme1, `${OFFICE}theme+xml`],
  'xl/sharedStrings.xml': [strings, `${SHEET}sharedStrings+xml`],
  'xl/styles.xml': [styles, `${SHEET}styles+xml`],
  'xl/vbaProject.bin': [Buffer.from('macros'), x.types.vba],
  'xl/calcChain.xml': [`${HEAD}<calcChain xmlns="${MAIN}"><c r="D2" i="1"/></calcChain>`, `${SHEET}calcChain+xml`],
  'xl/connections.xml': [`${HEAD}<connections xmlns="${MAIN}"><connection id="1" name="Mine" type="1" refreshedVersion="6" saveData="1"><dbPr connection="DSN=x" command="SELECT 1"/></connection></connections>`, `${SHEET}connections+xml`],
  'xl/queryTables/queryTable1.xml': [queryTable, `${SHEET}queryTable+xml`],
  'xl/tables/table1.xml': [table, `${SHEET}table+xml`],
  'xl/tables/_rels/table1.xml.rels': rels({rId1: [`${REL}/queryTable`, '../queryTables/queryTable1.xml']}),
  'xl/model/item.data': [Buffer.from('a data model'), `${OFFICE}model+data`],
  'xl/persons/person.xml': [persons, `${EXCEL}person+xml`],
  'xl/comments1.xml': [comments, `${SHEET}comments+xml`],
  'xl/threadedComments/threadedComment1.xml': [threads, `${EXCEL}threadedcomments+xml`],
  'xl/drawings/vmlDrawing1.vml': vml,
  'xl/drawings/_rels/vmlDrawing1.vml.rels': rels({rId1: ['image', '../media/image2.emf']}),
  'xl/drawings/vmlDrawing2.vml': vmlHeader,
  'xl/drawings/_rels/vmlDrawing2.vml.rels': rels({rId1: ['image', '../media/image3.png']}),
  'xl/ctrlProps/ctrlProp1.xml': [`${HEAD}<formControlPr xmlns="${X14}" objectType="CheckBox" fmlaLink="Data!$C$2" lockText="1"/>`, `${EXCEL}controlproperties+xml`],
  'xl/activeX/activeX1.xml': [
    `${HEAD}<ax:ocx ax:classid="{D7053240-CE69-11CD-A777-00DD01143C57}" ax:persistence="persistStreamInit" r:id="rId1" xmlns:ax="${MS}/2006/activeX" xmlns:r="${REL}"/>`,
    'application/vnd.ms-office.activeX+xml',
  ],
  'xl/activeX/_rels/activeX1.xml.rels': rels({rId1: [`${MS}/2006/relationships/activeXControlBinary`, 'activeX1.bin']}),
  'xl/activeX/activeX1.bin': [Buffer.from('a button'), 'application/vnd.ms-office.activeX'],
  'xl/printerSettings/printerSettings1.bin': [Buffer.from('a printer'), `${SHEET}printerSettings`],
  'xl/customProperty1.bin': [Buffer.from('a property'), `${SHEET}customProperty`],
  'xl/slicers/slicer1.xml': [slicer('Region', 'Slicer_Region', 'Region'), `${EXCEL}slicer+xml`],
  'xl/slicers/slicer2.xml': [slicer('Total', 'Slicer_Total', 'Total'), `${EXCEL}slicer+xml`],
  'xl/slicerCaches/slicerCache1.xml': [slicerCache, `${EXCEL}slicerCache+xml`],
  'xl/slicerCaches/slicerCache2.xml': [tableSlicerCache, `${EXCEL}slicerCache+xml`],
  'xl/timelines/timeline1.xml': [timeline, `${EXCEL}timeline+xml`],
  'xl/timelineCaches/timelineCache1.xml': [timelineCache, `${EXCEL}timelineCache+xml`],
  'xl/drawings/drawing1.xml': [
    drawing(anchor([10, 1], crop) + controlAnchor(1026, [8, 1, 1, 2]) + controlAnchor(1027, [8, 4, 1, 2]) + anchor([12, 1], slicerFrame(5, 'Total'))),
    x.types.drawing,
  ],
  'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['image', '../media/image1.png']}),
  'xl/drawings/drawing2.xml': [
    drawing(anchor([4, 1], chartFrame(2, 'rId1')) + anchor([10, 1], slicerFrame(3, 'Region')) + anchor([10, 14], timelineFrame(4, 'Day'))),
    x.types.drawing,
  ],
  'xl/drawings/_rels/drawing2.xml.rels': rels({rId1: ['chart', '../charts/chart1.xml']}),
  'xl/charts/chart1.xml': [
    chart({sheet: 'Pivot', inner: {before: '<c:pivotSource><c:name>[Book1.xlsm]Pivot!PivotTable1</c:name><c:fmtId val="0"/></c:pivotSource>'}}),
    x.types.chart,
  ],
  'xl/pivotTables/pivotTable1.xml': [pivotTable, `${SHEET}pivotTable+xml`],
  'xl/pivotTables/_rels/pivotTable1.xml.rels': rels({rId1: [`${REL}/pivotCacheDefinition`, '../pivotCache/pivotCacheDefinition1.xml']}),
  'xl/pivotCache/pivotCacheDefinition1.xml': [pivotCache, `${SHEET}pivotCacheDefinition+xml`],
  'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': rels({rId1: [`${REL}/pivotCacheRecords`, 'pivotCacheRecords1.xml']}),
  'xl/pivotCache/pivotCacheRecords1.xml': [pivotRecords, `${SHEET}pivotCacheRecords+xml`],
  'xl/metadata.xml': [metadata, `${SHEET}sheetMetadata+xml`],
  'xl/richData/rdrichvalue.xml': rich('rvData', 'rdrichvalue', '<rv s="0"><v>0</v><v>5</v></rv>'),
  'xl/richData/rdrichvaluestructure.xml': rich('rvStructures', 'rdrichvaluestructure', '<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s>'),
  'xl/richData/richValueRel.xml': rich('richValueRels', 'richvaluerel', '<rel r:id="rId1"/>'),
  'xl/richData/_rels/richValueRel.xml.rels': rels({rId1: ['image', '../media/image4.png']}),
  'xl/media/image1.png': PNG,
  'xl/media/image2.emf': Buffer.from('a picture'),
  'xl/media/image3.png': Buffer.concat([PNG, Buffer.from('header')]),
  'xl/media/image4.png': Buffer.concat([PNG, Buffer.from('in a cell')]),
  'customXml/item1.xml': '<mine xmlns="urn:mine">1</mine>',
  'customXml/_rels/item1.xml.rels': rels({rId1: [`${REL}/customXmlProps`, 'itemProps1.xml']}),
  'customXml/itemProps1.xml': [
    `${HEAD}<ds:datastoreItem ds:itemID="{66666666-FFFF-4FFF-8FFF-000000000001}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
    `${OFFICE}customXmlProperties+xml`,
  ],
});

// {name: content} or {name: [content, content type]} => the file
const pack = parts => {
  const zip = new JSZip();
  const overrides = [];
  Object.keys(parts).forEach(name => {
    const [content, type] = Array.isArray(parts[name]) ? parts[name] : [parts[name]];
    zip.file(name, content);
    if (type) overrides.push(`<Override PartName="/${name.replace(/&/g, '&amp;')}" ContentType="${type}"/>`);
  });
  zip.file(
    '[Content_Types].xml',
    `${HEAD}<Types xmlns="${PACKAGE}/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="${OFFICE}vmlDrawing"/>${overrides.join(
      ''
    )}</Types>`
  );
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

module.exports = {everything, pack, THREAD, ANA, MAIN, REL, MS, X14, X15, XM, SHEET, EXCEL, ROOT, ext, alternate, compat};
