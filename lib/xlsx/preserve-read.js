// Finds the parts of a file that oxcel does not model but must not lose: charts and the shapes around
// them, chart sheets, macros and links to other workbooks. Nothing here is run or interpreted.
//
// They go to the models as `preserved`:
//  worksheet: {sheetName, codeName, drawing: {anchors: [{xml, ids, after}], rels}}
//  workbook: {sheetNames, codeName, macros, chartsheets: [{name, state, id, after, part}], externalLinks}
// A part is {name, contentType, data, rels}, or {name, contentType, medium} for a picture that the
// workbook has. A rel is {Id, Type, part}, or {Id, Type, Target, TargetMode} for what is not in the file.
const {SaxesParser} = require('saxes');
const RelType = require('./rel-type');
const findMedium = require('./find-medium');

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const CHART_DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const STRICT = 'http://purl.oclc.org/ooxml/';

const MAX_DEPTH = 10;

// The content types that may be at the start of each kind
const KINDS = {
  macros: /^application\/vnd\.ms-office\.vbaProject$/i,
  chartsheet: /spreadsheetml\.chartsheet\+xml$/i,
  externalLink: /spreadsheetml\.externalLink\+xml$/i,
};
const MACROS = /^application\/vnd\.ms-office\.vbaProject/i;
// What oxcel writes itself, and macros: a chart may not bring them
const FOREIGN = /vbaProject|macrosheet|\.main\+xml|officedocument\.theme\+xml|spreadsheetml\.\w+\+xml|package\.(relationships|core)|extended-properties/i;

// Calls `open` for each element, or gives false if the XML is broken
const scan = (xml, open, more = {}) => {
  const parser = new SaxesParser({xmlns: true});
  const refuse = error => {
    throw error;
  };
  parser.on('error', refuse);
  parser.on('doctype', () => refuse(new Error('a doctype')));
  parser.on('opentag', node => open(node, parser));
  Object.keys(more).forEach(name => parser.on(name, value => more[name](value, parser)));
  try {
    parser.write(xml).close();
    return true;
  } catch (error) {
    return false;
  }
};

// The values of the attributes of an XML text, to look for many ids in one pass
const valuesOf = text => {
  const values = new Set();
  const attribute = /=\s*(["'])([^"'<]*)\1/g;
  for (let match = attribute.exec(text); match; match = attribute.exec(text)) values.add(match[2]);
  return values;
};

// One regular expression for the element would take minutes with a file made for that
const withoutPivotSource = text => {
  const open = /<((?:[\w-]+:)?)pivotSource\b/.exec(text);
  const close = open ? text.indexOf(`</${open[1]}pivotSource`, open.index) : -1;
  const end = close < 0 ? -1 : text.indexOf('>', close);
  return end < 0 ? text : text.slice(0, open.index) + text.slice(end + 1);
};

// The name of a part that a rel points to, or undefined if it is not in the package
const resolveTarget = (base, target) => {
  if (/[\\?#]|^[a-z][a-z0-9+.-]*:|^\/\//i.test(target)) return undefined;
  const path = target.startsWith('/') ? [] : base.split('/').slice(0, -1);
  for (const segment of target.split('/')) {
    if (segment === '..') {
      if (!path.length) return undefined;
      path.pop();
    } else if (segment && segment !== '.') {
      path.push(segment);
    }
  }
  return path.join('/');
};

const relsNameOf = name => name.replace(/[^/]*$/, '_rels/$&.rels');

// `names` are the files of the zip, `getData(name)` gives a promise of a Buffer
class Package {
  constructor(names, getData, model) {
    this.index = new Map(names.map(name => [name.toLowerCase(), name]));
    this.getData = getData;
    this.model = model;
    this.parts = new Map();
  }

  find(name) {
    return name && this.index.get(name.toLowerCase());
  }

  async text(name) {
    return (await this.getData(name)).toString();
  }

  async _typeOf(name) {
    if (!this.types) {
      this.types = {parts: new Map(), extensions: new Map()};
      const list = this.find('[Content_Types].xml');
      if (list) {
        scan(await this.text(list), ({local, attributes}) => {
          const get = key => (attributes[key] ? attributes[key].value : '');
          if (local === 'Override') {
            this.types.parts.set(get('PartName').slice(1).toLowerCase(), get('ContentType'));
          } else if (local === 'Default') {
            this.types.extensions.set(get('Extension').toLowerCase(), get('ContentType'));
          }
        });
      }
    }
    const lower = name.toLowerCase();
    return this.types.parts.get(lower) || this.types.extensions.get(lower.split('.').pop());
  }

  // The rels of a part, or null if they are broken
  async relsOf(name) {
    const file = this.find(relsNameOf(name));
    if (!file) return [];
    const rels = [];
    const isGood = scan(await this.text(file), ({local, attributes}) => {
      if (local !== 'Relationship') return;
      const {Id, Type, Target, TargetMode} = attributes;
      rels.push({
        Id: Id.value,
        Type: Type.value,
        Target: Target.value,
        TargetMode: TargetMode && TargetMode.value,
      });
    });
    return isGood && new Set(rels.map(({Id}) => Id)).size === rels.length ? rels : null;
  }

  // A rel with its part, or null if it goes nowhere
  async follow(base, {Id, Type, Target, TargetMode}, kind, depth = 0) {
    // never opened, and it stays outside
    if (TargetMode === 'External') return {Id, Type, Target, TargetMode};
    // a place in this workbook
    if (Type === RelType.Hyperlink) return Target.startsWith('#') ? {Id, Type, Target} : null;
    const part = await this.load(resolveTarget(base, Target), kind, depth);
    return part && {Id, Type, part};
  }

  // A part with all that hangs from it, or null if something that it needs is not there
  async load(target, kind, depth = 0) {
    const name = this.find(target);
    if (!name || depth > MAX_DEPTH) return null;
    const key = `${kind}:${name}`;
    if (!this.parts.has(key)) {
      // while it loads, for those that go in circles
      this.parts.set(key, null);
      this.parts.set(key, await this._load(name, kind, depth));
    }
    return this.parts.get(key);
  }

  async _load(name, kind, depth) {
    const contentType = await this._typeOf(name);
    if (!contentType) return null;
    if (kind === 'macros') {
      if (!(depth ? MACROS : KINDS.macros).test(contentType)) return null;
    } else if (!depth && KINDS[kind]) {
      if (!KINDS[kind].test(contentType)) return null;
    } else if (FOREIGN.test(contentType)) {
      return null;
    }

    const medium = this._mediumOf(name);
    if (medium) return {name, contentType, medium};

    const rels = await this.relsOf(name);
    if (!rels) return null;
    let data = await this.getData(name);
    const isXml = /xml$/i.test(contentType);
    const kept = [];
    let used;
    for (const rel of rels) {
      const next = await this.follow(name, rel, kind, depth + 1);
      if (next) {
        kept.push(next);
      } else if (isXml) {
        if (!used) used = valuesOf(data.toString());
        if (used.has(rel.Id)) return null;
      }
    }

    if (/drawingml\.chart\+xml$/i.test(contentType) && data.includes('pivotSource')) {
      // pivot tables of a file are lost. Without this it is a normal chart of the same cells
      data = Buffer.from(withoutPivotSource(data.toString()));
    }
    return {name, contentType, data, rels: kept};
  }

  // the picture of the workbook, so that each is once in the file
  _mediumOf(name) {
    const {media, mediaIndex} = this.model;
    const [, file] = /^xl\/media\/([^/]+)$/.exec(name) || [];
    return file && Object.prototype.hasOwnProperty.call(mediaIndex, file) ? media[mediaIndex[file]] : undefined;
  }
}

// The children of a drawing: [{xml, name, rIds, ids, anchors, isPicture, isLost}], or null if this is
// not a drawing. `anchors` is how many of them DrawingXform finds
const split = text => {
  const units = [];
  let extra = [];
  let unit;
  let depth = 0;
  let from = 0;
  let isDrawing = true;
  const isGood = scan(
    text,
    (node, parser) => {
      const {name, local, uri, attributes} = node;
      if (depth === 0) {
        isDrawing = local === 'wsDr' && uri === DRAWING;
        // what the children need of it, for they go to another element
        extra = Object.values(attributes).filter(({uri: space}) => space === XMLNS || space === COMPATIBILITY);
      } else if (isDrawing) {
        if (depth === 1) {
          unit = {name, attributes, rIds: new Set(), ids: [], anchors: 0, isPicture: false, isLost: false, hasDiagram: false};
          units.push(unit);
          // an attribute cannot have this character
          from = text.lastIndexOf('<', parser.position - 1);
        }
        if (name === 'xdr:twoCellAnchor' || name === 'xdr:oneCellAnchor') unit.anchors++;
        if (depth === 2 && name === 'xdr:pic' && unit.anchors) unit.isPicture = true;
        if (uri === DRAWING && local === 'cNvPr' && attributes.id) unit.ids.push(+attributes.id.value);
        // a slicer, or a control that lives in another part. Those parts are lost
        if (local === 'compatExt') unit.isLost = true;
        if (local === 'graphicData' && attributes.uri && /slicer/i.test(attributes.uri.value)) unit.isLost = true;
        if (local === 'relIds' && /\/diagram$/.test(uri)) unit.hasDiagram = true;
        if (uri.startsWith(STRICT)) unit.isLost = true;
        Object.values(attributes).forEach(({uri: space, value}) => {
          if (space === RELATIONSHIPS && value) unit.rIds.add(value);
        });
      }
      depth++;
    },
    {
      closetag(_node, {position}) {
        depth--;
        if (depth !== 1 || !isDrawing) return;
        unit.xml = text.slice(from, position);
      },
    }
  );
  if (!isGood || !isDrawing) return null;

  units.forEach(child => {
    const start = `<${child.name}`;
    // these name the prefixes in a text
    const isAlternate = /(?:Requires|Ignorable|ProcessContent|MustUnderstand)=/.test(child.xml) || extra.some(({uri}) => uri === COMPATIBILITY);
    const missing = extra
      .filter(({name}) => !child.attributes[name])
      .filter(({name, local, uri}) => uri !== XMLNS || name === 'xmlns' || isAlternate || child.xml.includes(`${local}:`))
      .filter(({name, value}) => !(name === 'xmlns:xdr' && value === DRAWING))
      .filter(({name, value}) => !(name === 'xmlns:a' && value === 'http://schemas.openxmlformats.org/drawingml/2006/main'))
      .map(({name, value}) => ` ${name}="${value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')}"`);
    child.xml = start + missing.join('') + child.xml.slice(start.length);
    delete child.attributes;
  });
  return units;
};

const SHAPES = /<(?:[\w-]+:)?(?:graphicFrame|sp|grpSp|cxnSp|contentPart|absoluteAnchor|AlternateContent)\b/;

// true if the API has a picture for this anchor
const hasMedium = (anchor, rels, mediaIndex) => {
  const rId = anchor && anchor.picture && anchor.picture.rId;
  const rel = rId && rels.get(rId);
  return !!rel && findMedium(rel.Target, mediaIndex) !== undefined;
};

const readDrawing = async (pack, base, rel) => {
  const {model} = pack;
  const name = pack.find(resolveTarget(base, rel.Target));
  if (!name || rel.TargetMode === 'External') return undefined;
  const [, key] = /^xl\/drawings\/([a-zA-Z0-9]+)[.]xml$/.exec(name) || [];
  const byId = list => new Map(list.map(item => [item.Id, item]));
  const imageRels = byId((key && model.drawingRels[key]) || []);
  const isImage = anchor => hasMedium(anchor, imageRels, model.mediaIndex);

  const text = await pack.text(name);
  // most drawings have only pictures, and need no second look
  if (key && model.drawings[key] && !SHAPES.test(text) && model.drawings[key].anchors.every(isImage)) return undefined;
  const units = split(text);
  if (!units) return undefined;
  // ExcelJS does not know the prefix, and then it fails
  if (key && !model.drawings[key]) model.drawings[key] = {anchors: []};
  const {anchors = []} = (key && model.drawings[key]) || {};

  let first = 0;
  const isKnown = units.map(unit => {
    unit.models = anchors.slice(first, first + unit.anchors).filter(isImage);
    first += unit.anchors;
    return unit.isPicture && unit.models.length > 0;
  });
  if (isKnown.every(Boolean)) return undefined;

  const rels = await pack.relsOf(name);
  if (!rels) return undefined;
  const relOf = byId(rels);
  const kept = new Map();
  const used = new Set();
  const anchorsKept = [];
  let hasDiagram = false;
  let after = 0;
  for (const [i, unit] of units.entries()) {
    if (isKnown[i]) {
      after++;
      continue;
    }
    if (unit.isLost) {
      after += unit.models.length;
      continue;
    }
    let isWhole = true;
    for (const rId of unit.rIds) {
      if (!kept.has(rId)) {
        const found = relOf.get(rId);
        kept.set(rId, found ? await pack.follow(name, found, 'drawing') : null);
      }
      if (!kept.get(rId)) isWhole = false;
    }
    if (!isWhole) {
      after += unit.models.length;
      continue;
    }
    anchorsKept.push({xml: unit.xml, ids: unit.ids, after});
    unit.rIds.forEach(rId => used.add(kept.get(rId)));
    if (unit.hasDiagram) hasDiagram = true;
    // these pictures are in the shape
    unit.models.forEach(anchor => (anchor.isInShape = true));
  }
  if (hasDiagram) {
    // the last look of a SmartArt. Its data has the id of this rel, but not as other elements do
    for (const drawingRel of rels.filter(({Id, Type}) => !kept.has(Id) && /\/diagramDrawing$/.test(Type))) {
      const found = await pack.follow(name, drawingRel, 'drawing');
      if (found) used.add(found);
    }
  }
  return anchorsKept.length ? {anchors: anchorsKept, rels: [...used]} : undefined;
};

// Adds `preserved` to a model with all the parts parsed, before it is reconciled
const preserve = async (model, names, getData) => {
  const pack = new Package(names, getData, model);
  // the shapes of a chart look like a drawing, and with rels ExcelJS fails there
  for (const key of Object.keys(model.drawingRels)) {
    if (!model.drawings[key]) {
      const name = pack.find(`xl/drawings/${key}.xml`);
      let isShapes = false;
      if (name) {
        scan(await pack.text(name), ({local, uri}) => {
          if (local === 'userShapes' && uri === CHART_DRAWING) isShapes = true;
        });
      }
      if (isShapes) model.drawings[key] = {anchors: []};
    }
  }

  // the theme of a chart is not a theme of the workbook
  Object.keys(model.themes).forEach(name => {
    if (/<(?:[\w-]+:)?themeOverride\b/.test(model.themes[name].slice(0, 1000))) delete model.themes[name];
  });

  const bookRels = model.workbookRels || [];
  const {externalReferences = [], codeName} = model;
  delete model.externalReferences;
  delete model.codeName;
  const others = new Set([RelType.Chartsheet, RelType.VbaProject, RelType.ExternalLink]);
  const withDrawing = model.worksheets.filter(({drawing}) => drawing);
  if (!withDrawing.length && !bookRels.some(({Type}) => others.has(Type))) return;

  const book = 'xl/workbook.xml';
  const preserved = {};

  const macros = bookRels.find(({Type}) => Type === RelType.VbaProject);
  const macrosRel = macros && (await pack.follow(book, macros, 'macros'));
  if (macrosRel && macrosRel.part) {
    preserved.macros = macrosRel.part;
    if (codeName) preserved.codeName = codeName;
  }

  // formulas use the position in this list, so it is all or nothing
  const links = [];
  for (const rId of externalReferences) {
    const rel = bookRels.find(({Id, Type}) => Id === rId && Type === RelType.ExternalLink);
    const found = rel && (await pack.follow(book, rel, 'externalLink'));
    if (found && found.part) links.push(found.part);
  }
  if (links.length && links.length === externalReferences.length) preserved.externalLinks = links;

  const chartsheets = [];
  const before = [];
  for (const {id, name, state, rId} of model.sheets || []) {
    const rel = bookRels.find(({Id}) => Id === rId);
    if (rel && rel.Type === RelType.Chartsheet) {
      const found = await pack.follow(book, rel, 'chartsheet');
      if (found && found.part) chartsheets.push({id, name, state, after: before.slice(), part: found.part});
    } else {
      before.push(id);
    }
  }
  if (chartsheets.length) preserved.chartsheets = chartsheets;

  const drawings = new Map();
  for (const worksheet of withDrawing) {
    const rels = model.worksheetRels[worksheet.sheetNo] || [];
    const rel = rels.find(({Id}) => Id === worksheet.drawing.rId);
    if (rel) {
      const drawing = await readDrawing(pack, `xl/worksheets/sheet${worksheet.sheetNo}.xml`, rel);
      if (drawing) drawings.set(worksheet, drawing);
    }
  }

  if (!drawings.size && !Object.keys(preserved).length) return;
  model.preserved = preserved;
  const sheetNames = new Map((model.sheets || []).map(({rId, name}) => [rId, name]));
  const nameOf = new Map();
  bookRels.forEach(({Id, Target}) => {
    if (sheetNames.has(Id)) nameOf.set(resolveTarget(book, Target.trim()), sheetNames.get(Id));
  });
  model.worksheets.forEach(worksheet => {
    const own = {sheetName: nameOf.get(`xl/worksheets/sheet${worksheet.sheetNo}.xml`)};
    if (drawings.has(worksheet)) own.drawing = drawings.get(worksheet);
    if (preserved.macros && worksheet.codeName) own.codeName = worksheet.codeName;
    worksheet.preserved = own;
  });
  preserved.sheetNames = model.worksheets.map(({preserved: {sheetName}}) => sheetName).filter(Boolean);
};

module.exports = {Package, scan, preserve, relsNameOf, resolveTarget};
