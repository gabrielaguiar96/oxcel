// Finds what a file has and oxcel does not model, for it must not get lost: pivot tables, charts and
// shapes, controls, macros, elements of a sheet... Nothing here is run or interpreted. The rule is to
// keep all, except what oxcel writes itself and what would be wrong in the new file.
//
// It goes to the models as `preserved`:
//  worksheet: {sheetName, codeName, elements, rels, drawing: {anchors: [{xml, ids, after}], rels}, vml...}
//  workbook: {sheetNames, codeName, elements, rels, rootRels, macros, externalLinks, styles...
//             chartsheets: [{name, state, id, after, part, kind}]}
// `elements` is a list of texts, each a child of the root of the sheet or of the workbook with all its
// namespaces. See keep/capture.js.
// A part is {name, contentType, data, rels}, or {name, contentType, medium} for a picture that the
// workbook has. A rel is {Id, Type, part}, or {Id, Type, Target, TargetMode} for what is not in the file.
/* eslint-disable no-await-in-loop */
const RelType = require('./rel-type');
const lazy = require('../utils/lazy')({
  Sax: () => require('../utils/sax'),
  findMedium: () => require('./find-medium'),
  DxfXform: () => require('./xform/style/dxf-xform'),
  rules: () => require('./keep/rules'),
  Xml: () => require('./keep/xml'),
  Capture: () => require('./keep/capture'),
  Styles: () => require('./keep/styles'),
  ReadSheet: () => require('./keep/read-sheet'),
  Hash: () => require('./keep/hash'),
  Cells: () => require('./keep/cells'),
  Warnings: () => require('./keep/warnings'),
  Links: () => require('./keep/links'),
  Notes: () => require('./keep/notes'),
  Pivots: () => require('./keep/pivots'),
  MacroSheets: () => require('./keep/macro-sheets'),
  Damage: () => require('./damage'),
});

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const CHART_DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const STRICT = 'http://purl.oclc.org/ooxml/';

const MAX_DEPTH = 10;
// bytes of a part that is kept
const MAX_SCAN = 1024 * 1024;
const isUtf16 = bytes => bytes[0] >= 0xfe || !bytes[0] || !bytes[1];

const OTHER_SHEETS = {
  [RelType.Chartsheet]: 'chartsheet',
  [RelType.Dialogsheet]: 'dialogsheet',
  [RelType.Macrosheet]: 'macrosheet',
  [RelType.IntlMacrosheet]: 'macrosheet',
};

// The content types that may be at the start of each kind
const KINDS = {
  macros: /^application\/vnd\.ms-office\.vbaProject$/i,
  chartsheet: /spreadsheetml\.chartsheet\+xml$/i,
  dialogsheet: /spreadsheetml\.dialogsheet\+xml$/i,
  macrosheet: /ms-excel\.(?:intl)?macrosheet\+xml$/i,
  externalLink: /spreadsheetml\.externalLink\+xml$/i,
};
const MACROS = /vbaProject|macrosheet|attachedToolbars/i;
// What oxcel writes itself, and what it never keeps: no other part may bring them
const COMMENTS = /spreadsheetml\.comments\+xml$/i;
const FOREIGN =
  /\.main\+xml|spreadsheetml\.(?:worksheet|chartsheet|dialogsheet|styles|sharedStrings|comments|table|calcChain|volatileDependencies|externalLink|revision\w*|userNames)\+xml|officedocument\.theme\+xml|package\.(?:relationships|core|digital)|extended-properties/i;

// Calls `open` for each element, or gives false if the XML is broken
const scan = (xml, open, more = {}) => {
  const parser = new lazy.Sax.SaxParser({xmlns: true});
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

const USUAL_TARGET = /^(?:\.\.\/)?(?:\w+\/)*\w+\.\w+$/;

// The name of a part that a rel points to, or undefined if it is not in the package
const resolveTarget = (base, target) => {
  // sheet1.xml, or ../tables/table1.xml
  if (USUAL_TARGET.test(target)) {
    const isAbove = target.startsWith('../');
    let folder = base.slice(0, Math.max(base.lastIndexOf('/'), 0));
    if (isAbove && !folder) return undefined;
    if (isAbove) folder = folder.slice(0, Math.max(folder.lastIndexOf('/'), 0));
    const path = isAbove ? target.slice(3) : target;
    return folder ? `${folder}/${path}` : path;
  }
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

// an attribute that needs a rel
const HAS_RELS = /\s(?:r:(?:id|embed|link|pict)|o:relid)\s*=\s*["']\w/;

const relsNameOf = name => {
  const at = name.lastIndexOf('/') + 1;
  return `${name.slice(0, at)}_rels/${name.slice(at)}.rels`;
};

// `names` are the files of the zip, `getData(name)` gives a promise of a Buffer
class Package {
  // `damage` is where it says which parts are not whole. See damage.js
  // `texts` has some of the parts, and `plain` the names of the tables that are all in the models
  constructor(names, getData, model, damage = new lazy.Damage.Damage(), {texts = new Map(), plain = new Set()} = {}) {
    this.damage = damage;
    this.index = new Map(names.map(name => [name.toLowerCase(), name]));
    this.getData = getData;
    this.model = model;
    this.parts = new Map();
    this.texts = texts;
    this.plain = plain;
  }

  find(name) {
    return name && this.index.get(name.toLowerCase());
  }

  resolve(base, target) {
    return resolveTarget(base, target);
  }

  async text(name) {
    const text = this.texts.get(name);
    return text === undefined ? (await this.getData(name)).toString() : text;
  }

  // xlsx.js has closed the tags of the drawings that it reads
  async vmlText(name) {
    return this.texts.get(name) || lazy.Notes.closeTags(await this.text(name));
  }

  async _typeOf(name) {
    if (!this.types) {
      this.types = {parts: new Map(), extensions: new Map()};
      const list = this.find('[Content_Types].xml');
      if (list) {
        const text = await this.text(list);
        this.damage.look(list, text);
        const isGood = scan(text, ({local, attributes}) => {
          const get = key => (attributes[key] ? attributes[key].value : '');
          if (local === 'Override') {
            this.types.parts.set(get('PartName').slice(1).toLowerCase(), get('ContentType'));
          } else if (local === 'Default') {
            this.types.extensions.set(get('Extension').toLowerCase(), get('ContentType'));
          }
        });
        if (!isGood) this.damage.add(list, 'cannot be read');
      }
    }
    const lower = name.toLowerCase();
    return this.types.parts.get(lower) || this.types.extensions.get(lower.split('.').pop());
  }

  hasRels(name) {
    return this.find(relsNameOf(name)) !== undefined;
  }

  // The rels of a part, or null if they are broken
  async relsOf(name) {
    const file = this.find(relsNameOf(name));
    if (!file) return [];
    const rels = [];
    const text = await this.text(file);
    this.damage.look(file, text);
    const isGood = scan(text, ({local, attributes}) => {
      if (local !== 'Relationship') return;
      const {Id, Type, Target, TargetMode} = attributes;
      // nobody can use it, and Excel does not mind
      if (!Id || !Type || !Target) return;
      rels.push({
        Id: Id.value,
        Type: Type.value,
        Target: Target.value,
        TargetMode: TargetMode && TargetMode.value,
      });
    });
    if (isGood && new Set(rels.map(({Id}) => Id)).size === rels.length) return rels;
    this.damage.add(file, 'cannot be read');
    return null;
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
    // Excel itself writes this one for a picture that is gone
    if (target && !name && !/(?:^|\/)NULL$/i.test(target)) this.damage.add(target, 'is missing');
    if (!name || depth > MAX_DEPTH) return null;
    // the sheets and the workbook may both point to a part, and then it is the same one
    const isMacro = kind === 'macros' || kind === 'macrosheet';
    if (!depth && KINDS[kind] && !KINDS[kind].test(await this._typeOf(name))) return null;
    const key = `${isMacro ? kind : (!depth && KINDS[kind] && kind) || ''}:${name}`;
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
    // `load` looked at the first one
    if (depth || !KINDS[kind]) {
      if (MACROS.test(contentType) !== (kind === 'macros')) return null;
      // the comments of a worksheet are in its model
      if (FOREIGN.test(contentType) && !(kind === 'macrosheet' && COMMENTS.test(contentType))) return null;
    }

    const medium = this._mediumOf(name);
    if (medium) return {name, contentType, medium};

    const rels = await this.relsOf(name);
    if (!rels) return null;
    const data = await this.getData(name);
    const isXml = /xml$/i.test(contentType);
    if (isXml && !this.damage.lookAt(name, data)) return null;
    // the data of a pivot table may be very big, and then only its ends count
    if (isXml && data.length < MAX_SCAN && !isUtf16(data) && !scan(data.toString(), () => {})) {
      this.damage.add(name, 'cannot be read');
      return null;
    }
    const kept = [];
    const isVml = /vmlDrawing$/i.test(contentType);
    if ((isXml || isVml) && !rels.length && HAS_RELS.test(data.toString())) {
      this.damage.add(relsNameOf(name), 'is missing');
      return null;
    }
    let used;
    for (const rel of rels) {
      const next = await this.follow(name, rel, kind, depth + 1);
      if (next) {
        kept.push(next);
      } else if (rel.Type === RelType.PivotCacheDefinition) {
        // a pivot table without its data: Excel would have to repair the file
        return null;
      } else if (isXml) {
        if (!used) used = valuesOf(data.toString());
        if (used.has(rel.Id)) return null;
      }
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
          unit = {
            name,
            attributes,
            rIds: new Set(),
            ids: [],
            anchors: 0,
            isPicture: false,
            isLost: false,
            hasDiagram: false,
            slicers: [],
            controls: [],
          };
          units.push(unit);
          // an attribute cannot have this character
          from = text.lastIndexOf('<', parser.position - 1);
        }
        if (name === 'xdr:twoCellAnchor' || name === 'xdr:oneCellAnchor') unit.anchors++;
        if (depth === 2 && name === 'xdr:pic' && unit.anchors) unit.isPicture = true;
        if (uri === DRAWING && local === 'cNvPr' && attributes.id) unit.ids.push(+attributes.id.value);
        // the picture is of cells, and the API has no place for them
        if (local === 'cameraTool') unit.isPicture = false;
        // these live in other parts, and stay if those do
        if (local === 'compatExt' && attributes.spid) unit.controls.push(attributes.spid.value);
        if ((local === 'slicer' || local === 'timeslicer') && attributes.name) unit.slicers.push(attributes.name.value);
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
    const isAlternate =
      /(?:Requires|Ignorable|ProcessContent|MustUnderstand)=/.test(child.xml) ||
      extra.some(({uri}) => uri === COMPATIBILITY);
    const missing = extra
      .filter(({name}) => !child.attributes[name])
      .filter(
        ({name, local, uri}) => uri !== XMLNS || name === 'xmlns' || isAlternate || child.xml.includes(`${local}:`)
      )
      .filter(({name, value}) => !(name === 'xmlns:xdr' && value === DRAWING))
      .filter(
        ({name, value}) => !(name === 'xmlns:a' && value === 'http://schemas.openxmlformats.org/drawingml/2006/main')
      )
      .map(
        ({name, value}) => ` ${name}="${value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')}"`
      );
    child.xml = start + missing.join('') + child.xml.slice(start.length);
    delete child.attributes;
  });
  return units;
};

const SHAPES = /<(?:[\w-]+:)?(?:graphicFrame|sp|grpSp|cxnSp|contentPart|absoluteAnchor|AlternateContent|cameraTool)\b/;

// true if the API has a picture for this anchor
const hasMedium = (anchor, rels, mediaIndex) => {
  const rId = anchor && anchor.picture && anchor.picture.rId;
  const rel = rId && rels.get(rId);
  return !!rel && lazy.findMedium(rel.Target, mediaIndex) !== undefined;
};

const readDrawing = async (pack, base, rel, {slicers = [], vml}) => {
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
    const hasControl = spid => !!vml && vml.shapes.some(({id}) => id === spid);
    let isWhole =
      !unit.isLost && unit.controls.every(hasControl) && unit.slicers.every(slicer => slicers.includes(slicer));
    for (const rId of unit.rIds) {
      if (!kept.has(rId)) {
        const found = relOf.get(rId);
        kept.set(rId, found ? await pack.follow(name, found, 'drawing') : null);
      }
      if (!kept.get(rId)) isWhole = false;
    }
    if (!isWhole) {
      pack.warnings.add('shapes', pack.sheetName);
      after += unit.models.length;
      continue;
    }
    const anchor = {xml: unit.xml, ids: unit.ids, after};
    if (unit.slicers.length) anchor.slicers = unit.slicers;
    anchorsKept.push(anchor);
    unit.rIds.forEach(rId => used.add(kept.get(rId)));
    if (unit.hasDiagram) hasDiagram = true;
    // these pictures are in the shape
    unit.models.forEach(own => (own.isInShape = true));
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

// The rels of a part that oxcel does not write itself. `skip(rel)` is true for those that it does
const readRels = async (pack, base, rels, skip) => {
  const kept = [];
  for (const rel of rels.filter(item => !skip(item))) {
    const found = await pack.follow(base, rel, 'other');
    if (found) kept.push(found);
    else pack.warnings.add('parts', pack.sheetName);
  }
  return kept;
};

const BOOK = 'xl/workbook.xml';
const WORKBOOK_TYPES = new Set([
  RelType.Worksheet,
  RelType.Styles,
  RelType.Theme,
  RelType.SharedStrings,
  RelType.ExternalLink,
  RelType.VbaProject,
  // Excel makes these again
  RelType.CalcChain,
  RelType.VolatileDependencies,
  ...Object.keys(OTHER_SHEETS),
]);
const ROOT_TYPES = new Set([RelType.OfficeDocument, RelType.CoreProperties, RelType.ExtenderProperties]);

// what the workbook has: elements, parts, macros, links and the sheets that are no worksheets
const readWorkbook = async (pack, model, {externalReferences, codeName, text}, ignored) => {
  const {warnings} = pack;
  const bookRels = model.workbookRels || [];
  const preserved = {};
  const follow = (rel, kind) => rel && pack.follow(BOOK, rel, kind);

  const macros = bookRels.find(({Type}) => Type === RelType.VbaProject);
  const macrosRel = await follow(macros, 'macros');
  if (macrosRel && macrosRel.part) preserved.macros = macrosRel.part;
  else if (macros) warnings.add('macros');

  // formulas use the position in this list, so it is all or nothing
  const links = [];
  const linkRels = bookRels.filter(({Type}) => Type === RelType.ExternalLink);
  // the first one with that number
  const linkById = new Map(linkRels.map(rel => [rel.Id, rel]).reverse());
  for (const rId of externalReferences) {
    const found = await follow(linkById.get(rId), 'externalLink');
    if (found && found.part) links.push(found.part);
  }
  if (links.length && links.length === externalReferences.length) preserved.externalLinks = links;
  else externalReferences.forEach(() => warnings.add('externalLinks'));

  const others = [];
  const before = [];
  // the first one with that number, as anywhere else
  const bookRelOf = new Map(bookRels.map(rel => [rel.Id, rel]).reverse());
  // the names that only one of these sheets has: the workbook knows those of worksheets
  const names = new Map();
  (model.definedNames || []).forEach(name => {
    if (name.localSheetId === undefined) return;
    if (!names.has(name.localSheetId)) names.set(name.localSheetId, []);
    names.get(name.localSheetId).push(name);
  });
  const taken = new Set();
  for (const [index, {id, name, state, rId}] of (model.sheets || []).entries()) {
    const rel = bookRelOf.get(rId);
    const kind = rel && OTHER_SHEETS[rel.Type];
    if (kind) {
      const found = await follow(rel, kind);
      if (found && found.part) {
        const sheet = {id, name, state, after: before.slice(), part: found.part};
        if (kind !== 'chartsheet') Object.assign(sheet, {kind, Type: rel.Type});
        if (names.has(index)) {
          sheet.names = names.get(index).map(({name: own, ranges, formula, attributes}) => ({
            name: own,
            formula: formula || ranges.join(','),
            ...(attributes && {attributes}),
          }));
          names.get(index).forEach(own => taken.add(own));
        }
        others.push(sheet);
      } else {
        warnings.add('sheets');
      }
    } else {
      before.push(id);
    }
  }
  if (others.length) preserved.chartsheets = others;
  if (taken.size) model.definedNames = model.definedNames.filter(name => !taken.has(name));
  if (codeName && (preserved.macros || others.some(({kind}) => kind))) preserved.codeName = codeName;

  const top = lazy.Capture.topOf(text);
  if (!top || top.uri !== MAIN) return preserved;

  bookRels.forEach(({Type}) => /\/(revisionHeaders|usernames)$/.test(Type) && warnings.add('sharedWorkbook'));
  let rels = await readRels(
    pack,
    BOOK,
    bookRels,
    ({Type}) => WORKBOOK_TYPES.has(Type) || /\/(revisionHeaders|usernames)$/.test(Type)
  );
  const relOf = new Map(rels.map(rel => [rel.Id, rel]));
  const elements = lazy.Capture.capture(text, lazy.rules.workbook, {
    main: MAIN,
    ignored,
    isKept: ids => ids.every(id => relOf.has(id)),
    lost: () => warnings.add('parts'),
  });
  if (elements.length) preserved.elements = elements;

  const caches = [];
  top
    .find(['pivotCaches'])
    .forEach(node =>
      lazy.Xml.innerOf(text, node).forEach(({attributes}) => {
        const id = [...attributes].find(([name]) => /:id$/.test(name));
        const rel = id && relOf.get(id[1]);
        if (rel && rel.part) caches.push({cacheId: +attributes.get('cacheId'), part: rel.part, Id: rel.Id});
      })
    );
  if (caches.length) preserved.pivotCaches = caches.map(({cacheId, part}) => ({cacheId, part}));
  // these get their rel with their element
  const all = elements.join('');
  const listed = new Set(caches.map(({Id}) => Id).filter(id => !all.includes(`"${id}"`)));
  rels = rels.filter(({Id}) => !listed.has(Id));
  if (rels.length) preserved.rels = rels;
  return preserved;
};

// The caches that no pivot table uses stay, for there was a reason. The others go with their tables
const markCaches = (caches, sheets) => {
  const used = new Set();
  sheets.forEach(({rels = []}) =>
    rels
      .filter(({Type, part}) => Type === RelType.PivotTable && part && part.rels)
      .forEach(({part}) => part.rels.forEach(rel => used.add(rel.part)))
  );
  caches.forEach(cache => {
    if (!used.has(cache.part)) cache.isAlone = true;
  });
};

// true if something looks for a format by its position
const usesFormats = (pack, sheets, elements) =>
  elements.concat(sheets.flatMap(({elements: own = []}) => own)).some(xml => /dxfId="/i.test(xml)) ||
  [...pack.parts.values()].some(
    part => part && part.data && /(?:pivotTable|macrosheet)\+xml$/i.test(part.contentType) && part.data.includes('dxfId=')
  ) ||
  Object.values(pack.model.tables).some(
    ({preserved}) => preserved && (preserved.elements || []).some(xml => /dxfId="/i.test(xml))
  );

const readStyles = async (pack, model, sheets) => {
  const name = pack.find('xl/styles.xml');
  if (!name || !model.styles) return undefined;
  const text = await pack.text(name);
  const top = lazy.Capture.topOf(text);
  if (!top || top.uri !== MAIN || !(model.styles && model.styles.model)) return undefined;
  const styles = {};
  const elements = lazy.Capture.capture(text, lazy.rules.styleSheet, {main: MAIN});
  if (elements.length) styles.elements = elements;
  const {dxfs = []} = model.styles.model;
  if (dxfs.length) {
    // tables, filters and pivot tables use the position in this list
    const list = lazy.Styles.dxfsOf(text, MAIN);
    const xform = new lazy.DxfXform();
    // a file may have the same one for each rule
    const plain = new Set();
    const isPlain = (xml, i) => {
      if (plain.has(xml)) return true;
      const {numFmt, ...style} = dxfs[i];
      if (numFmt || xform.toXml(style) !== xml) return false;
      plain.add(xml);
      return true;
    };
    if (list.length === dxfs.length && (usesFormats(pack, sheets, elements) || !list.every(isPlain))) {
      styles.dxfs = list.map((xml, i) => ({xml, key: lazy.Styles.dxfKey(dxfs[i])}));
      styles.dxfs.forEach((item, i) => lazy.Styles.setOrigin(dxfs[i], item));
    }
  }
  return Object.keys(styles).length ? styles : undefined;
};

// Keeps with each pivot table the number formats that it has, for their numbers are of the file
const readFormats = ({parts, model}) => {
  const codes = (model.styles && model.styles.index && model.styles.index.numFmt) || [];
  parts.forEach(part => {
    if (!part || !part.data || !/pivot(Table|CacheDefinition)\+xml$/i.test(part.contentType)) return;
    const numFmts = lazy.Pivots.formatsOf(part.data, id => codes[id]);
    if (numFmts) part.numFmts = numFmts;
  });
};

// How to read the texts aloud: {texts: [{key, xml}], fonts: {id: font}}
const readTexts = async (pack, model) => {
  const {sharedStrings} = model;
  const name = pack.find('xl/sharedStrings.xml');
  if (!name || !sharedStrings || sharedStrings.hasPhonetics === false) return undefined;
  const text = await pack.text(name);
  const texts = text.includes('<rPh') ? lazy.Cells.readPhonetics(text, i => sharedStrings.getString(i)) : [];
  if (!texts.length) return undefined;
  const all = (model.styles && model.styles.model && model.styles.model.fonts) || [];
  const fonts = {};
  texts.forEach(({xml}) => {
    const [, id] = /\sfontId="(\d+)"/.exec(xml) || [];
    if (all[id]) fonts[id] = all[id];
  });
  return {texts, fonts};
};

const ROOT_WARNINGS = {'digital-signature/origin': 'signatures'};

// what hangs from the package itself: custom properties, the ribbon, a small picture of the file...
const readRoot = async (pack, model) => {
  const isDropped = ({Type}) => Object.keys(ROOT_WARNINGS).find(end => Type.endsWith(end));
  const rels = model.globalRels || [];
  rels
    .map(isDropped)
    .filter(Boolean)
    .forEach(end => pack.warnings.add(ROOT_WARNINGS[end]));
  const own = await readRels(pack, '', rels, rel => ROOT_TYPES.has(rel.Type) || isDropped(rel));
  const root = own.length ? {rootRels: own} : {};
  for (const [key, file] of [
    ['app', 'docProps/app.xml'],
    ['core', 'docProps/core.xml'],
  ]) {
    const name = pack.find(file);
    const elements = name ? lazy.Capture.capture(await pack.text(name), lazy.rules[key], {main: lazy.rules[key].main}) : [];
    if (elements.length) root[key] = elements;
  }
  return root;
};

// The pictures of the theme that goes to the next file. `xml` tells whether it is still that one
const readTheme = async (pack, {themes}) => {
  const name = themes.theme1 ? 'theme1' : Object.keys(themes)[0];
  if (!name) return undefined;
  const base = `xl/theme/${name}.xml`;
  const rels = await readRels(pack, base, (await pack.relsOf(base)) || [], () => false);
  return rels.length ? {xml: themes[name], rels} : undefined;
};

// Adds `preserved` to a model with all the parts parsed, before it is reconciled. `outsides` are the
// texts of the sheets without their rows. Gives the warnings
const preserve = async (model, names, getData, {outsides = {}, ignoreNodes = [], damage, texts, plain} = {}) => {
  const warnings = new lazy.Warnings.Warnings();
  const pack = new Package(names, getData, model, damage, {texts, plain});
  pack.warnings = warnings;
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

  // the same with other namespaces. ExcelJS reads only some of it, and never writes it
  const book = pack.find(BOOK);
  const bookText = book ? await pack.text(book) : '';
  const isStrict = bookText.includes(`"${STRICT}spreadsheetml/main"`);
  if (isStrict) {
    warnings.add('strict');
    return warnings;
  }

  const sheetNames = new Map((model.sheets || []).map(({rId, name}) => [rId, name]));
  const nameOf = new Map();
  bookRels.forEach(({Id, Target}) => {
    if (sheetNames.has(Id)) nameOf.set(resolveTarget(BOOK, Target.trim()), sheetNames.get(Id));
  });
  const idOf = new Map((model.sheets || []).map(({id, name}) => [name, id]));

  const preserved = await readWorkbook(pack, model, {externalReferences, codeName, text: bookText}, ignoreNodes);
  Object.assign(preserved, await readRoot(pack, model));
  (preserved.chartsheets || []).forEach(({kind, part}) => {
    if (kind !== 'macrosheet' || part.cells) return;
    const {sharedStrings, styles} = model;
    part.cells = lazy.MacroSheets.readMacroSheet(
      part.data.toString(),
      number => (sharedStrings ? sharedStrings.getString(number) : undefined),
      number => (styles ? styles.getStyleModel(number) : undefined)
    );
  });

  const phonetics = await readTexts(pack, model);
  if (phonetics) preserved.phonetics = phonetics;
  const hasMetadata = (preserved.rels || []).some(({Type}) => Type === RelType.SheetMetadata);
  const cellNames = [...(hasMetadata ? ['cm', 'vm'] : []), ...(phonetics ? ['ph'] : [])];

  const sheets = new Map();
  for (const worksheet of model.worksheets) {
    const part = `xl/worksheets/sheet${worksheet.sheetNo}.xml`;
    const rels = model.worksheetRels[worksheet.sheetNo] || [];
    pack.sheetName = nameOf.get(part);
    const {own = {}, slicers} = await lazy.ReadSheet.readSheet(pack, worksheet, {
      part,
      rels,
      readRels,
      ignored: ignoreNodes,
      text: (outsides[worksheet.sheetNo] || {}).text || '',
    });
    const rel = worksheet.drawing && rels.find(({Id}) => Id === worksheet.drawing.rId);
    const drawing = rel && (await readDrawing(pack, part, rel, {slicers, vml: own.vml}));
    if (drawing) own.drawing = drawing;
    const {rows} = outsides[worksheet.sheetNo] || {};
    if (rows) own.rows = rows;
    // a sheet without links does not need the module
    const links = (worksheet.hyperlinks || []).length
      ? lazy.Links.readLinks(worksheet, rels, (count, isMost) =>
        warnings.add(isMost ? 'overlappingHyperlinks.many' : 'overlappingHyperlinks', pack.sheetName, count)
      )
      : undefined;
    if (links) own.links = links;
    // the rows are parsed by now, and this looks at them again
    if (cellNames.length && pack.find(part)) {
      const cells = lazy.Cells.readCells(await getData(pack.find(part)), cellNames);
      if (cells) own.cells = cells;
    }
    if (worksheet.codeName && preserved.codeName) own.codeName = worksheet.codeName;
    if (Object.keys(own).length) sheets.set(worksheet, own);
  }
  pack.sheetName = undefined;
  const hasTables = await lazy.ReadSheet.readTables(pack);

  const styles = await readStyles(pack, model, [...sheets.values()]);
  if (styles) preserved.styles = styles;
  readFormats(pack);
  const theme = await readTheme(pack, model);
  if (theme) preserved.theme = theme;
  if (preserved.pivotCaches) markCaches(preserved.pivotCaches, [...sheets.values()]);

  if (!sheets.size && !hasTables && !Object.keys(preserved).length) return warnings;
  // a sheet can go to another workbook, and what it has in common with this one cannot
  preserved.book = lazy.Hash.hash(bookText);
  model.preserved = preserved;
  model.worksheets.forEach(worksheet => {
    const sheetName = nameOf.get(`xl/worksheets/sheet${worksheet.sheetNo}.xml`);
    worksheet.preserved = {sheetName, sheetId: idOf.get(sheetName), book: preserved.book, ...sheets.get(worksheet)};
  });
  preserved.sheetNames = model.worksheets.map(({preserved: {sheetName}}) => sheetName).filter(Boolean);
  return warnings;
};

module.exports = {Package, scan, preserve, relsNameOf, resolveTarget};
