// Files with parts that oxcel does not model, made from XML that is written here, and a check that
// a file is a sound package.
const path = require('path');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');
const {ORDER, parts: partsOf} = require('./oracle');

const theme1 = verquire('xlsx/xml/theme1');

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const TYPE = 'application/vnd.openxmlformats-officedocument.';

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64'
);

const types = {
  xlsx: `${TYPE}spreadsheetml.sheet.main+xml`,
  xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  chart: `${TYPE}drawingml.chart+xml`,
  chartEx: 'application/vnd.ms-office.chartex+xml',
  drawing: `${TYPE}drawing+xml`,
  chartShapes: `${TYPE}drawingml.chartshapes+xml`,
  chartsheet: `${TYPE}spreadsheetml.chartsheet+xml`,
  externalLink: `${TYPE}spreadsheetml.externalLink+xml`,
  package: `${TYPE}spreadsheetml.sheet`,
  themeOverride: `${TYPE}themeOverride+xml`,
  style: 'application/vnd.ms-office.chartstyle+xml',
  colors: 'application/vnd.ms-office.chartcolorstyle+xml',
  vba: 'application/vnd.ms-office.vbaProject',
  vbaSignature: 'application/vnd.ms-office.vbaProjectSignature',
};

const relTypes = {
  sheet: `${REL}/worksheet`,
  chartsheet: `${REL}/chartsheet`,
  drawing: `${REL}/drawing`,
  chart: `${REL}/chart`,
  chartEx: 'http://schemas.microsoft.com/office/2014/relationships/chartEx',
  image: `${REL}/image`,
  hyperlink: `${REL}/hyperlink`,
  package: `${REL}/package`,
  chartShapes: `${REL}/chartUserShapes`,
  themeOverride: `${REL}/themeOverride`,
  externalLink: `${REL}/externalLink`,
  externalPath: `${REL}/externalLinkPath`,
  style: 'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
  colors: 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
  vba: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
  vbaSignature: 'http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature',
};

// {rId1: ['chart', '../charts/chart1.xml'], rId2: ['image', 'https://...', 'External']}
const rels = map =>
  `${HEAD}<Relationships xmlns="${PACKAGE}/relationships">${Object.keys(map)
    .map(id => {
      const [type, target, mode] = map[id];
      return `<Relationship Id="${id}" Type="${relTypes[type] || type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`;
    })
    .join('')}</Relationships>`;

const relsNameOf = name => `${path.posix.dirname(name)}/_rels/${path.posix.basename(name)}.rels`;

const chart = ({sheet = 'Data', title = 'Sales', inner = ''} = {}) => {
  const text = `<a:p><a:r><a:t>${title}</a:t></a:r></a:p>`;
  return `${HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}">${
    inner.before || ''
  }<c:chart><c:title><c:tx><c:rich><a:bodyPr/>${text}</c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>${sheet}!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Total</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:srgbClr val="C0504D"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>${sheet}!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>${sheet}!$B$2:$B$4</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart>${
    inner.after || ''
  }</c:chartSpace>`;
};

const chartEx = ({sheet = 'Data'} = {}) =>
  `${HEAD}<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>${sheet}!$B$2:$B$4</cx:f></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`;

const place = (col, row, width = 5, height = 12) =>
  `<xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${col +
    width}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + height}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`;
const anchor = (at, content) =>
  `<xdr:twoCellAnchor editAs="oneCell">${place(...at)}${content}<xdr:clientData/></xdr:twoCellAnchor>`;

const XFRM = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>';
const frame = (id, name, uri, data) =>
  `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${uri}">${data}</a:graphicData></a:graphic></xdr:graphicFrame>`;
const chartFrame = (id, rId, name = `Chart ${id}`) =>
  frame(
    id,
    name,
    'http://schemas.openxmlformats.org/drawingml/2006/chart',
    `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="${rId}"/>`
  );
const chartExFrame = (id, rId) =>
  `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">${frame(
    id,
    `Chart ${id}`,
    'http://schemas.microsoft.com/office/drawing/2014/chartex',
    `<cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:r="${REL}" r:id="${rId}"/>`
  )}</mc:Choice><mc:Fallback>${shape(0, 'old', 'This chart is not available')}</mc:Fallback></mc:AlternateContent>`;
const picture = (id, rId, attributes = '') =>
  `<xdr:pic${attributes}><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Picture ${id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${REL}" r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;
function shape(id, name, text, {macro = '', textlink = '', more = ''} = {}) {
  return `<xdr:sp macro="${macro}" textlink="${textlink}"><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}">${more}</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;
}
const connector = id =>
  `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="Line ${id}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>${XFRM}<a:prstGeom prst="line"><a:avLst/></a:prstGeom></xdr:spPr></xdr:cxnSp>`;
const group = (id, content) =>
  `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="Group ${id}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></xdr:grpSpPr>${content}</xdr:grpSp>`;
const drawing = (content, attributes = '') =>
  `${HEAD}<xdr:wsDr xmlns:xdr="${DRAWING}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"${attributes}>${content}</xdr:wsDr>`;

const ROWS =
  '<sheetFormatPr defaultRowHeight="15"/><sheetData><row r="1"><c r="A1" t="str"><v>Month</v></c><c r="B1" t="str"><v>Total</v></c></row><row r="2"><c r="A2" t="str"><v>Jan</v></c><c r="B2"><v>10</v></c></row><row r="3"><c r="A3" t="str"><v>Feb</v></c><c r="B3"><v>30</v></c></row><row r="4"><c r="A4" t="str"><v>Mar</v></c><c r="B4"><v>20</v></c></row></sheetData>';

// Makes a file. `sheets` is [{name, drawing, rels, codeName, chartsheet}], and `drawing` is the name of the
// part. `parts` is {name: content} or {name: [content, content type]}, and `others` more elements for the list of sheets
const build = async ({sheets, others = '', parts = {}, type = types.xlsx, codeName, workbookRels = {}, workbook = '', names = ''}) => {
  const all = {};
  const overrides = {'xl/workbook.xml': type};
  const bookRels = {};
  const items = sheets.map((sheet, i) => {
    const id = i + 1;
    const isChart = !!sheet.chartsheet;
    const name = isChart ? `xl/chartsheets/sheet${id}.xml` : `xl/worksheets/sheet${id}.xml`;
    bookRels[`rId${id}`] = [isChart ? 'chartsheet' : 'sheet', name.slice(3)];
    overrides[name] = isChart ? types.chartsheet : `${TYPE}spreadsheetml.worksheet+xml`;
    const own = {...sheet.rels};
    if (sheet.drawing) own.rId1 = ['drawing', sheet.drawing];
    if (Object.keys(own).length) all[relsNameOf(name)] = rels(own);
    const code = sheet.codeName ? `<sheetPr codeName="${sheet.codeName}"/>` : '';
    const link = sheet.drawing ? '<drawing r:id="rId1"/>' : '';
    all[name] = isChart
      ? `${HEAD}<chartsheet xmlns="${MAIN}" xmlns:r="${REL}">${code || '<sheetPr/>'}<sheetViews><sheetView workbookViewId="0"/></sheetViews>${link}</chartsheet>`
      : `${HEAD}<worksheet xmlns="${MAIN}" xmlns:r="${REL}">${code}${ROWS}${link}${sheet.after || ''}</worksheet>`;
    return `<sheet name="${sheet.name}" sheetId="${id}"${sheet.state ? ` state="${sheet.state}"` : ''} r:id="rId${id}"/>`;
  });
  all['xl/workbook.xml'] = `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><workbookPr${
    codeName ? ` codeName="${codeName}"` : ''
  }/><sheets>${items.join('')}${others}</sheets>${workbook}${names && `<definedNames>${names}</definedNames>`}</workbook>`;
  all['xl/_rels/workbook.xml.rels'] = rels({...bookRels, rId99: [`${REL}/theme`, 'theme/theme1.xml'], ...workbookRels});
  all['xl/theme/theme1.xml'] = theme1;
  overrides['xl/theme/theme1.xml'] = `${TYPE}theme+xml`;
  all['_rels/.rels'] = rels({rId1: [`${REL}/officeDocument`, 'xl/workbook.xml']});
  Object.keys(parts).forEach(name => {
    const [content, contentType] = Array.isArray(parts[name]) ? parts[name] : [parts[name]];
    all[name] = content;
    if (contentType) overrides[name] = contentType;
  });
  all['[Content_Types].xml'] = `${HEAD}<Types xmlns="${PACKAGE}/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="${TYPE}vmlDrawing"/>${Object.keys(
    overrides
  )
    .map(name => `<Override PartName="/${name}" ContentType="${overrides[name]}"/>`)
    .join('')}</Types>`;
  const zip = new JSZip();
  Object.keys(all).forEach(name => zip.file(name, all[name]));
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

// ---------------------------------------------------------------------------------------------

// Calls `f` with each element, and gives the names of those at the top
const each = (xml, f = () => {}) => {
  const parser = new SaxesParser({xmlns: true});
  const top = [];
  let depth = 0;
  parser.on('error', error => {
    throw error;
  });
  parser.on('opentag', node => {
    if (depth++ === 1) top.push(node.local);
    f(node, depth);
  });
  parser.on('closetag', () => depth--);
  parser.write(xml.toString()).close();
  return top;
};

const resolve = (base, target) =>
  target.startsWith('/') ? target.slice(1) : path.posix.normalize(path.posix.join(path.posix.dirname(base), target));

const UNIQUE_IN_XLSX = /vbaProject|macroEnabled\.main/;

// Fails if the file is not a sound package. Gives {parts, rels, types}: what is in it
const check = async buffer => {
  const found = await partsOf(buffer);
  const names = Object.keys(found);
  const lower = names.map(name => name.toLowerCase());
  expect(new Set(lower).size, 'names that differ only in case').to.equal(names.length);

  const defaults = {};
  const overrides = {};
  each(found['[Content_Types].xml'], ({local, attributes}) => {
    const get = name => attributes[name].value;
    if (local === 'Default') {
      expect(Object.keys(defaults), 'one Default for an extension').not.to.include(get('Extension').toLowerCase());
      defaults[get('Extension').toLowerCase()] = get('ContentType');
    } else if (local === 'Override') {
      expect(Object.keys(overrides), 'one Override for a part').not.to.include(get('PartName').slice(1));
      overrides[get('PartName').slice(1)] = get('ContentType');
    }
  });
  Object.keys(overrides).forEach(name => expect(names, 'the part of an Override').to.include(name));
  const typeOf = name => overrides[name] || defaults[name.split('.').pop().toLowerCase()];

  const allRels = {};
  const reached = new Set(['[Content_Types].xml']);
  names
    .filter(name => /(^|\/)_rels\/[^/]*\.rels$/.test(name))
    .forEach(name => {
      const source = name.replace(/(^|\/)_rels\/([^/]*)\.rels$/, '$1$2');
      if (source) expect(names, `the part of ${name}`).to.include(source);
      reached.add(name);
      allRels[source] = {};
      each(found[name], ({local, attributes}) => {
        if (local !== 'Relationship') return;
        const rel = {};
        Object.keys(attributes).forEach(key => (rel[key] = attributes[key].value));
        expect(Object.keys(allRels[source]), `ids of ${name}`).not.to.include(rel.Id);
        allRels[source][rel.Id] = rel;
        if (rel.TargetMode === 'External' || rel.Target.startsWith('#')) return;
        rel.part = resolve(source, rel.Target);
        expect(names, `target ${rel.Target} of ${name}`).to.include(rel.part);
        reached.add(rel.part);
      });
    });

  names.forEach(name => {
    if (name === '[Content_Types].xml') return;
    expect(typeOf(name), `content type of ${name}`).to.be.a('string');
    // ExcelJS writes all the pictures of a workbook, used or not
    if (!/^xl\/media\/image\d+\./.test(name)) expect(reached.has(name), `somebody uses ${name}`).to.equal(true);
    if (!/xml$/.test(typeOf(name)) || name.endsWith('.rels') || /^image\/xml$/.test(typeOf(name))) return;
    // each r:id is in the rels of the part
    const isDrawing = typeOf(name) === types.drawing;
    const ids = [];
    const top = each(found[name], node => {
      Object.values(node.attributes).forEach(({uri, value}) => {
        if (uri === REL && value) expect(Object.keys(allRels[name] || {}), `${node.name} of ${name}`).to.include(value);
      });
      if (isDrawing && node.local === 'cNvPr' && node.attributes.id.value !== '0') ids.push(node.attributes.id.value);
    });
    if (isDrawing) {
      expect(new Set(ids).size, `ids of the shapes of ${name}: ${ids}`).to.equal(ids.length);
      top.forEach(tag => expect(['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor', 'AlternateContent']).to.include(tag));
      each(found[name], ({uri, local}, depth) => {
        expect(uri, `the namespace of ${local} in ${name}`).not.to.equal('');
        if (depth === 1 || (depth === 2 && local !== 'AlternateContent')) expect(uri).to.equal(DRAWING);
      });
    }
    if (/^xl\/worksheets\//.test(name)) {
      // it goes where its content goes
      top.forEach((tag, i) => {
        if (tag !== 'AlternateContent') return;
        const own = ORDER.filter(slot => found[name].includes(`<${slot}>`) && !top.includes(slot));
        top[i] = own.find(slot => slot === 'controls' || slot === 'oleObjects') || tag;
      });
      expect(top).to.deep.equal(ORDER.filter(tag => top.includes(tag)).flatMap(tag => top.filter(t => t === tag)));
    }
  });

  const mainType = typeOf('xl/workbook.xml');
  if (mainType === types.xlsx) {
    names.forEach(name => expect(typeOf(name) || '', `${name} in a .xlsx`).not.to.match(UNIQUE_IN_XLSX));
  } else {
    expect(mainType).to.match(/macroEnabled/);
  }

  const sheets = [];
  each(found['xl/workbook.xml'], ({local, attributes}) => {
    if (local !== 'sheet') return;
    sheets.push({
      name: attributes.name.value,
      id: attributes.sheetId.value,
      state: attributes.state && attributes.state.value,
      part: allRels['xl/workbook.xml'][attributes['r:id'].value].part,
    });
  });
  expect(new Set(sheets.map(({id}) => id)).size, 'ids of the sheets').to.equal(sheets.length);
  expect(new Set(sheets.map(({name}) => name.toLowerCase())).size, 'names of the sheets').to.equal(sheets.length);

  const follow = (from, type) =>
    Object.values(allRels[from] || {})
      .filter(({Type}) => Type === relTypes[type])
      .map(rel => rel.part || rel.Target);
  return {
    parts: found,
    text: name => found[name].toString(),
    names,
    rels: allRels,
    typeOf,
    mainType,
    sheets,
    follow,
    drawingOf: sheetName => follow(sheets.find(({name}) => name === sheetName).part, 'drawing')[0],
  };
};

module.exports = {
  PNG,
  HEAD,
  types,
  relTypes,
  rels,
  relsNameOf,
  chart,
  chartEx,
  place,
  anchor,
  frame,
  chartFrame,
  chartExFrame,
  picture,
  shape,
  connector,
  group,
  drawing,
  build,
  check,
};
