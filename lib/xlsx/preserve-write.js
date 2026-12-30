// Puts what preserve-read.js found back into a file. Only what a sheet or the workbook still uses is
// written, with the sheets and cells where they are now. The models are not changed, for the user may
// write them again.
const RelType = require('./rel-type');
const {themeOf} = require('./plan');
const rules = require('./keep/rules');
const {merge} = require('./keep/merge');
const lazy = require('../utils/lazy')({
  colCache: () => require('../utils/col-cache'),
  utils: () => require('../utils/utils'),
  SheetSizes: () => require('../utils/sheet-sizes'),
  Xml: () => require('./keep/xml'),
  References: () => require('./keep/references'),
  Moves: () => require('./keep/moves'),
  Warnings: () => require('./keep/warnings'),
  Links: () => require('./keep/links'),
  Metadata: () => require('./metadata'),
  Follow: () => require('./keep/follow'),
  Places: () => require('./keep/places'),
  Notes: () => require('./keep/notes'),
  Cells: () => require('./keep/cells'),
  Pivots: () => require('./keep/pivots'),
  Queries: () => require('./keep/queries'),
  MacroSheets: () => require('./keep/macro-sheets'),
  LostFormulas: () => require('./keep/lost-formulas'),
  AutoFilterXform: () => require('./xform/sheet/auto-filter-xform'),
  DefinedNameXform: () => require('./xform/book/defined-name-xform'),
});

const relative = (from, to) => {
  const base = from.split('/').slice(0, -1);
  const path = to.split('/');
  while (base.length && path.length > 1 && base[0] === path[0]) {
    base.shift();
    path.shift();
  }
  return '../'.repeat(base.length) + path.join('/');
};

const FORMULAS = /(<((?:[\w.-]+:)?(?:f|sqref))(?:\s[^>]*)?>)([^<]+)(?=<\/\2\s*>)/g;
// of a shape, and of a picture of cells
const LINKED_TEXT = /(\s(?:textlink|cellRange)=)"([^"]+)"/g;
// of a query that asks for the value of a cell
const PARAMETERS = /(<(?:[\w.-]+:)?parameter\s[^<>]*?\scell=)"([^"]+)"/g;
// of a control
const LINKED_CELLS = /(\s(?:fmlaLink|fmlaRange|fmlaTxbx|fmlaGroup)=)"([^"]+)"/g;
const LINKED_SHAPES = /(<x:(Fmla(?:Link|Range|Txbx|Group|Pict))>)([^<]+)(?=<\/x:\2>)/g;
// in all the sheets the same part, though each sheet has a rel to it
const SHARED = /pivotCacheDefinition|pivotCacheRecords|slicerCache|timelineCache|connections|person|^image\//i;
const FORMATS = /\s(?:\w*DxfId|dxfId)="\d*"/g;
const DRAWINGS = 'xl/drawings/';

const isQuery = ({Type, part}) => !!part && /\/queryTable$/.test(Type);

// The numbers of the columns of a table: those of the file, and new ones for the others
const idsOf = (columns = []) => {
  const taken = new Set();
  const ids = columns.map(({preserved: text}) => {
    const id = text && +lazy.Xml.rootOf(text).attributes.get('id');
    if (!id || taken.has(id)) return undefined;
    taken.add(id);
    return id;
  });
  let next = Math.max(0, ...taken);
  return ids.map(id => id || ++next);
};

class PreservedParts {
  constructor(model, plan) {
    this.model = model;
    this.media = new Map(model.media.map(medium => [medium, `xl/media/${medium.name}.${medium.extension}`]));
    this.counts = new Map();
    this.plan = plan;
    this.references = plan.references;
    // [{name, contentType, data, rels}]
    this.parts = [];
    this.mediaTypes = new Map();
    this.written = new Map();
    this.owners = new Set();
  }

  // the names of the other parts. Most files keep no part, and need no list of them
  get taken() {
    if (!this._taken) this._taken = new Set(namesOf(this.model).map(name => name.toLowerCase()));
    return this._taken;
  }

  // A name that nobody has, as near to the old one as possible
  _nameFor(name) {
    const known = /^((?:[\w-]+\/){1,8})([\w-]*?)(\d*)\.(\w{1,8})$/.exec(name);
    const isGood = known && known[2] && name.length < 200 && !/(^|\/)_|\.rels$/i.test(name);
    const [folder, stem, extension] = isGood
      ? [known[1], known[2], known[4]]
      : ['xl/preserved/', 'part', (/\.(?!rels$)(\w{1,8})$/i.exec(name) || [])[1] || 'bin'];
    let result = isGood ? name : undefined;
    const key = `${folder}${stem}.${extension}`.toLowerCase();
    while (!result || this.taken.has(result.toLowerCase())) {
      this.counts.set(key, (this.counts.get(key) || 0) + 1);
      result = `${folder}${stem}${this.counts.get(key)}.${extension}`;
    }
    this.taken.add(result.toLowerCase());
    return result;
  }

  // Writes the part of a rel, and gives its name. `own` is the sheet that has it
  add(original, own, written = this.written) {
    const part = this.plan.partOf(original);
    const {medium, contentType} = part;
    if (medium && this.media.has(medium)) {
      const name = this.media.get(medium);
      this.mediaTypes.set(name, contentType);
      return name;
    }
    const known = written.get(part) || (SHARED.test(contentType) && this.written.get(part));
    if (known) return known;
    const name = this._nameFor(part.name);
    written.set(part, name);
    this.written.set(part, name);
    const data = lazy.Xml.toData(medium ? medium.buffer : this.plan.dataOf(part, own));
    const entry = {name, contentType, data};
    this.parts.push(entry);
    entry.rels = this.rels(this.plan.changedRels.get(part) || part.rels || [], name, own, written);
    return name;
  }

  rels(rels, from, own, written) {
    return rels.map(({Id, Type, Target, TargetMode, part}) => {
      if (part) return {Id, Type, Target: relative(from, this.add(part, own, written))};
      const link = this.references.link(Target, own);
      return TargetMode ? {Id, Type, Target: link, TargetMode} : {Id, Type, Target: link};
    });
  }

  addSheet(worksheet) {
    const {keep, preserved, drawing} = worksheet;
    const {own, vml} = keep;
    // A copy of a sheet needs charts of its own. Two sheets of a file may share a part
    const written = this.owners.has(preserved.sheetName) ? new Map() : this.written;
    this.owners.add(preserved.sheetName);
    if (keep.drawing) {
      drawing.anchors.forEach(anchor => {
        if (anchor.xml) anchor.xml = this.plan.inShapes(anchor.xml, own);
      });
      drawing.rels.push(...this.rels(keep.drawing.rels, `${DRAWINGS}${drawing.name}.xml`, own, written));
    }
    if (vml && vml.rels) keep.vmlRels = this.rels(vml.rels, `${DRAWINGS}vmlDrawing${worksheet.id}.vml`, own, written);
    worksheet.rels.push(...this.rels(keep.rels, `xl/worksheets/sheet${worksheet.id}.xml`, own, written));
  }

  addTable(table) {
    const rels = this.plan.relsOfTable(table);
    if (rels.length) table.preservedRels = this.rels(rels, `xl/tables/${table.target}`);
  }

  addToWorkbook({Id, Type, part, Target, TargetMode}) {
    if (!part) return {Id, Type, Target, TargetMode};
    return {Id, Type, Target: relative('xl/workbook.xml', this.add(part))};
  }
}

// ---------------------------------------------------------------------------------------------

// A control goes where its shape in the drawing goes, that is `place`. Here its offsets are pixels
const CORNER = ['col', 'colOff', 'row', 'rowOff'].map(name => lazy.Places.FIELDS[name]);
const moveControl = (xml, moves, place) => {
  return xml.replace(/(<x:Anchor>)([^<]*)(?=<\/x:Anchor>)/, (all, start, text) => {
    const numbers = text.split(',').map(Number);
    if (numbers.length !== 8 || numbers.some(Number.isNaN)) return all;
    if (place && place.br) {
      const own = [place.tl, place.br].flatMap(corner => CORNER.map(field => corner[field]));
      return start + own.map((n, i) => (i % 2 ? Math.round(n / lazy.SheetSizes.EMU_PER_PIXEL) : n)).join(', ');
    }
    [0, 4].forEach(i => (numbers[i] = lazy.Moves.moveEdge(numbers[i], moves, 'column')));
    [2, 6].forEach(i => (numbers[i] = lazy.Moves.moveEdge(numbers[i], moves, 'row')));
    return start + numbers.join(', ');
  });
};

// of a <sheetViews>
const TAB = /^(<sheetViews\b[^>]*><sheetView\b[^>]*?) tabSelected="[^"]*"/;

const isSheetOf = (worksheet, book) => !worksheet.preserved || worksheet.preserved.book === book;

// that only cells use
const OWN_METADATA = new Set(['XLDAPR', 'XLRICHVALUE']);
const METADATA_TYPES = new Set([
  RelType.SheetMetadata,
  RelType.RichValue,
  RelType.RichValueRel,
  RelType.RichValueStructure,
  RelType.RichValueTypes,
]);

// The rel to the cells of a sheet that belong to an XML map, after they moved. Undefined if all are gone
const followMapped = (rel, moves) => {
  const {part} = rel;
  if (!part || !/tableSingleCells\+xml$/i.test(part.contentType)) return rel;
  const xml = lazy.Xml.toData(part.data).toString();
  const {start} = lazy.Xml.rootOf(xml) || {};
  if (start === undefined) return rel;
  const result = lazy.Follow.change(xml.slice(start), ({local}, attributes) => {
    if (local !== 'singleXmlCell' || !attributes.has('r')) return undefined;
    const cell = lazy.Moves.moveReference(attributes.get('r'), moves);
    if (!cell) return lazy.Follow.DROP;
    attributes.set('r', cell);
    return undefined;
  });
  return result && {...rel, part: {...part, data: Buffer.from(xml.slice(0, start) + result)}};
};

// What of the file has a place in the new one. A sheet gets it as `keep`: {own, relIds, rels, elements,
// drawing: {anchors, rels}, vml}
class Plan {
  constructor(model, options, workbook) {
    this.model = model;
    this.workbook = workbook;
    this.hasMacros = !!options.macros;
    this.warnings = new lazy.Warnings.Warnings();
    this.preserved = model.preserved || {};
    this.references = new lazy.References.References(model.worksheets, model.preserved);
    this.same = new Map();
    this.byName = new Map();
    this.sheets = model.worksheets.filter(({preserved}) => preserved);
    this.changed = new Map();
    this.changedRels = new Map();
    this._prepareMetadata();
    this._prepareSheets();
    this._prepareSlicers();
  }

  // Two rels to a part give one part. After JSON they are two parts with the same content
  partOf(part) {
    if (part.medium || !SHARED.test(part.contentType)) return part;
    if (this.same.has(part)) return this.same.get(part);
    const others = this.byName.get(part.name) || [];
    let known = others.find(
      ({contentType, data}) => contentType === part.contentType && lazy.Xml.toData(data).equals(lazy.Xml.toData(part.data))
    );
    if (!known) {
      known = part;
      this.byName.set(part.name, others.concat(part));
    }
    this.same.set(part, known);
    return known;
  }

  // What the numbers `cm` and `vm` of the cells mean. See metadata.js and cell-pictures.js
  _prepareMetadata() {
    const find = type => ((this.preserved.rels || []).find(({Type, part}) => part && Type === type) || {}).part;
    const xmlOf = part => lazy.Xml.toData(part.data).toString();
    const part = find(RelType.SheetMetadata);
    const metadata = part && new lazy.Metadata.KeptMetadata(xmlOf(part));
    const parts = [RelType.RichValue, RelType.RichValueStructure, RelType.RichValueRel].map(find);
    const hasRels = own => {
      const ids = new Set((own.rels || []).map(({Id}) => Id));
      return (xmlOf(own).match(/:id="[^"]*"/g) || []).every(id => ids.has(id.slice(5, -1)));
    };
    // errors as #SPILL! need no media
    const [, structures, media] = parts;
    const isWhole =
      parts.every((own, i) => (own ? lazy.Xml.rootOf(xmlOf(own)) && hasRels(own) : i === 2)) &&
      (!!media || !xmlOf(structures).includes('"_rvRel:'));
    const isRich = parts.some(Boolean) || (!!metadata && metadata.has('XLRICHVALUE'));
    const isGood = !!metadata && !!metadata.root && (!isRich || isWhole);
    if (isGood) {
      this.metadata = metadata;
      this.metadataPart = part;
      if (isRich) this.pictureParts = parts;
    } else if (metadata || isRich) {
      this.isMetadataBroken = true;
      this.warnings.add('parts');
    }
  }

  // true if a part is of no use, for no cell of the new file has a number
  isIdle({Type}) {
    if (!METADATA_TYPES.has(Type)) return false;
    if (this.isMetadataBroken) return true;
    const {metadata, sheets} = this;
    if (!metadata || metadata.isChanged || this.model.dynamicArrays.number) return false;
    const isKnown = metadata.types.every(name => OWN_METADATA.has(name));
    return isKnown && !sheets.some(({keep}) => [...keep.cells.values()].some(({cm, vm}) => cm || vm));
  }

  _prepareSheets() {
    const {book} = this.preserved;
    this.byId = new Map();
    this.sheets.forEach(worksheet => {
      const {preserved, id, name} = worksheet;
      const own = this.references.sheetOf(name);
      const isForeign = !isSheetOf(worksheet, book);
      const isCopy = this.references.origins.get((preserved.sheetName || '').toLowerCase()) !== own;
      let rels = preserved.rels || [];
      if (isForeign) {
        // the numbers of connections, formats and views belong to the other workbook
        const has = rels.length;
        rels = rels.filter(
          ({Type}) => Type !== RelType.Slicer && Type !== RelType.Timeline && !/\/customProperty$/.test(Type)
        );
        if (has !== rels.length) this.warnings.add('elements.foreign', name);
      }
      if (own.moves.length) rels = rels.map(rel => followMapped(rel, own.moves)).filter(Boolean);
      const keep = {own, isCopy, isForeign, lost: new Set(), rels, lostSlicers: new Set()};
      worksheet.keep = keep;
      const pivots = rels.filter(lazy.Pivots.isPivotRel).map(({part}) => lazy.Pivots.nameOfPivot(lazy.Xml.toData(part.data)));
      keep.pivots = new Set(pivots);
      if (!isCopy && !isForeign) this.byId.set(preserved.sheetId === undefined ? id : preserved.sheetId, worksheet);
      if (preserved.vml) keep.vml = preserved.vml;
      const now = this.workbook.getWorksheet(id);
      keep.cells = lazy.Cells.followCells(isForeign ? undefined : preserved.cells, now, own.cellMoves, this.metadata);
      keep.rows = lazy.Cells.followRows(preserved.rows, own.cellMoves);
      this._followFilter(worksheet, own);
      if (preserved.links) keep.followLinks = links => lazy.Links.followLinks(preserved.links, now, own.cellMoves, links);
    });
  }

  // The model of the filter of a sheet has only its range, that moves with the cells. Its criteria are kept, and
  // they are for that range
  _followFilter(worksheet, {moves}) {
    const xml = (worksheet.preserved.elements || []).find(text => /^<autoFilter\b/.test(text));
    const now = lazy.AutoFilterXform.refOf(worksheet.autoFilter);
    if (!xml || !now) return;
    const ref = lazy.Xml.rootOf(xml).attributes.get('ref');
    if (now !== lazy.Moves.moveReference(ref, moves)) this.warnings.add('filters.gone', worksheet.name);
  }

  // Excel repairs a file with a slicer that filters nothing
  _prepareSlicers() {
    const caches = new Set();
    const isCache = ({Type, part}) => part && (Type === RelType.SlicerCache || Type === RelType.TimelineCache);
    this.lostCaches = new Set();
    const findPivot = (id, name) => {
      const worksheet = this.byId.get(id);
      return worksheet && worksheet.keep.pivots.has(name) ? worksheet : undefined;
    };
    const tables = this.sheets.filter(({keep}) => !keep.isCopy && !keep.isForeign).flatMap(({tables: own}) => own);
    const hasTable = (id, column) =>
      tables.some(
        ({preserved, columns = []}) =>
          preserved &&
          preserved.id === id &&
          columns.some(({preserved: xml}) => xml && +lazy.Xml.rootOf(xml).attributes.get('id') === column)
      );
    (this.preserved.rels || []).filter(isCache).forEach(({Id, part}) => {
      const {name, data} = lazy.Pivots.followSlicerCache(lazy.Xml.toData(part.data), {findPivot, hasTable});
      if (data) caches.add(name);
      else this.lostCaches.add(Id);
      this.changed.set(this.partOf(part), data);
    });
    this.sheets.forEach(({name, keep, preserved}) => {
      keep.rels
        .filter(({Type, part}) => part && (Type === RelType.Slicer || Type === RelType.Timeline))
        .forEach(({Id, part}) => {
          const {data, lost} = lazy.Pivots.followSlicers(lazy.Xml.toData(part.data), cache => !keep.isCopy && caches.has(cache));
          lost.forEach(slicer => keep.lostSlicers.add(slicer));
          if (lost.length) this.warnings.add(keep.isCopy ? 'slicers.copy' : 'slicers.gone', name, lost.length);
          if (!data) keep.lost.add(Id);
          else if (lost.length) this.changed.set(part, data);
        });
      if (keep.isForeign) (preserved.rels || []).forEach(rel => !keep.rels.includes(rel) && keep.lost.add(rel.Id));
      keep.rels = keep.rels.filter(({Id}) => !keep.lost.has(Id));
      const {drawing} = preserved;
      if (drawing) {
        const slicersOf = ({slicers = []}) => slicers;
        const {places = []} = preserved;
        const anchors = drawing.anchors
          .map((anchor, i) => (places[i] ? {...anchor, xml: lazy.Places.writePlace(anchor.xml, places[i])} : anchor))
          .filter(anchor => slicersOf(anchor).every(slicer => !keep.lostSlicers.has(slicer) && !keep.isForeign));
        keep.own.controls = new Map(
          places.flatMap((place, i) => (place ? (drawing.anchors[i].ids || []).map(id => [id, place]) : []))
        );
        if (anchors.length) keep.drawing = {anchors, rels: drawing.rels};
      }
      keep.relIds = new Set(keep.rels.map(({Id}) => Id));
      (preserved.threads || []).forEach(({Id}) => keep.relIds.add(Id));
    });
  }

  // -------------------------------------------------------------------------------------------
  // the texts of the parts

  inShapes(xml, own) {
    return this.references.isSame ? xml : this._replaceValues(xml, LINKED_TEXT, own);
  }

  _replaceValues(text, pattern, own) {
    return text.replace(pattern, (_all, start, formula) => `${start}"${this.references.encoded(formula, own)}"`);
  }

  _replace(text, pattern, own) {
    return text.replace(pattern, (_all, start, _tag, formula) => start + this.references.encoded(formula, own));
  }

  dataOf(part, own) {
    const {contentType} = part;
    // it is about the cells of now
    if (part.isNew) return lazy.Xml.toData(part.data);
    const {references} = this;
    const {styles} = this.model;
    const known = lazy.Xml.toData(this.changed.get(part) || part.data);
    const data = part.numFmts ? lazy.Pivots.withFormats(known, part.numFmts, code => styles._addNumFmtStr(code)) : known;
    if (/pivotCacheDefinition\+xml/i.test(contentType)) {
      const cache = (this.preserved.pivotCaches || []).find(({part: other}) => this.partOf(other) === part) || {};
      return lazy.Pivots.followCache({...part, data}, cache.prints, {workbook: this.workbook, references});
    }
    if (/pivotTable\+xml/i.test(contentType)) {
      const rel = (part.rels || []).find(({Type}) => Type === RelType.PivotCacheDefinition);
      return lazy.Pivots.followPivot(data, rel && rel.part && this.cacheIdOf(rel.part), (own && own.moves) || []);
    }
    let follow;
    if (/macrosheet\+xml/i.test(contentType)) {
      follow = text => this._macroSheetOf(text, part);
    } else if (/drawingml\.chart\+xml/i.test(contentType)) {
      const find = (name, pivot) => {
        const sheet = references.find(name, own);
        const worksheet = sheet && this.sheets.find(({id}) => id === sheet.id);
        return worksheet && worksheet.keep.pivots.has(pivot) ? sheet : undefined;
      };
      follow = text => {
        const formulas = references.isSame ? text : this._replace(text, FORMULAS, own);
        return lazy.Pivots.followPivotChart(formulas, find);
      };
    } else if (references.isSame) {
      return data;
    } else if (/chartshapes\+xml|drawing\+xml/i.test(contentType)) {
      follow = text => this._replaceValues(text, LINKED_TEXT, own);
    } else if (/chartex\+xml/i.test(contentType)) {
      follow = text => this._replace(text, FORMULAS, own);
    } else if (/controlproperties\+xml/i.test(contentType)) {
      follow = text => this._replaceValues(text, LINKED_CELLS, own);
    } else if (/vmlDrawing$/i.test(contentType)) {
      // of a dialog sheet: that of a sheet with cells is written with its notes
      follow = text => this._replace(text, LINKED_SHAPES, own);
    } else if (/connections\+xml/i.test(contentType)) {
      follow = text => this._replaceValues(text, PARAMETERS, own);
    } else {
      return data;
    }
    const text = data.toString();
    const result = follow(text);
    return result === text ? data : Buffer.from(result);
  }

  // The texts of the sheets with macros. This is before those of the rows, for a number that comes after
  // many of them is not the last one. See StringTable in fast-write.js
  addMacroTexts() {
    const {sheetList = [], sharedStrings} = this.model;
    this.macroTexts = new Map();
    sheetList.forEach(({chartsheet: part}) => {
      if (!part || !part.cells) return;
      const add = value => sharedStrings.addFirst(value === undefined || value === null ? '' : value);
      this.macroTexts.set(part, lazy.MacroSheets.renew(part.cells.strings, add));
    });
  }

  // A formula of a sheet that is no worksheet
  formulaOf(formula) {
    const {sheetNames} = this.model;
    // a name can be that of a sheet that is no worksheet, and `references` does not know these
    const moved = this.references.isSame ? formula : this.references.moved(formula);
    return sheetNames ? sheetNames.formula(moved) : moved;
  }

  _macroSheetOf(text, part) {
    const {styles, useStyles, sheetNames} = this.model;
    let xml = useStyles ? text : text.replace(FORMATS, '');
    if (sheetNames || !this.references.isSame) {
      xml = xml.replace(FORMULAS, (all, start, _tag, formula) => {
        const before = lazy.utils.xmlDecode(formula);
        const after = this.formulaOf(before);
        return after === before ? all : start + lazy.utils.xmlEncode(after);
      });
    }
    if (!part.cells) return xml;
    const looks = lazy.MacroSheets.renew(part.cells.styles, look => (useStyles && look ? styles.addStyleModel(look) : 0));
    return lazy.MacroSheets.writeMacroSheet(xml, this.macroTexts.get(part), looks);
  }

  // The number of the data of a pivot table. Two workbooks may have the same ones
  cacheIdOf(part) {
    if (!this.cacheIds) {
      this.cacheIds = new Map();
      const all = (this.preserved.elements || []).join('');
      this.takenCacheIds = new Set((all.match(/cacheId="\d+"/g) || []).map(text => +/\d+/.exec(text)[0]));
      (this.model.pivotTables || []).forEach(({cacheId}) => this.takenCacheIds.add(+cacheId));
      (this.preserved.pivotCaches || []).forEach(cache => this._addCache(this.partOf(cache.part), cache.cacheId));
    }
    const own = this.partOf(part);
    if (!this.cacheIds.has(own)) this._addCache(own);
    return this.cacheIds.get(own);
  }

  _addCache(part, id) {
    if (this.cacheIds.has(part)) return;
    let own = id;
    if (own === undefined || this.takenCacheIds.has(own)) own = Math.max(0, ...this.takenCacheIds) + 1;
    this.takenCacheIds.add(own);
    this.cacheIds.set(part, own);
  }

  // -------------------------------------------------------------------------------------------
  // tables

  // The numbers of tables and columns stay, for slicers and query tables use them
  numberTables(tables) {
    const taken = new Set();
    tables.forEach(table => {
      const {preserved} = table;
      const id = preserved && preserved.id;
      if (id && !taken.has(id)) {
        table.id = id;
        taken.add(id);
      } else {
        table.id = undefined;
      }
    });
    let next = 1;
    tables.forEach(table => {
      if (table.id !== undefined) return;
      while (taken.has(next)) next++;
      table.id = next;
      taken.add(next);
    });
    this._followQueries();
  }

  // After the numbers of the sheets in the file are known, and before the parts are written
  _followQueries() {
    const {model} = this;
    model.worksheets.forEach(worksheet => {
      worksheet.tables.forEach(table => {
        const rels = this.relsOfTable(table);
        const rel = rels.find(isQuery);
        if (!rel) return;
        const data = lazy.Xml.toData(rel.part.data);
        const before = data.toString();
        const ids = idsOf(table.columns);
        const columns = table.columns.map(({preserved: xml}, i) => {
          const field = xml && lazy.Xml.rootOf(xml).attributes.get('queryTableFieldId');
          return {id: ids[i], field: field === undefined ? undefined : +field};
        });
        const {text, ...query} = lazy.Queries.followFields(before, columns);
        const others = rels.filter(other => other !== rel);
        table.query = {...query, rels: others};
        if (text === undefined) {
          this.warnings.add('queryTables.gone', worksheet.name);
          return;
        }
        // two tables with the same model do not share it
        const isSame = text === before && !(worksheet.keep && worksheet.keep.isCopy);
        table.query.rels = [...others, isSame ? rel : {...rel, part: {...rel.part, data: Buffer.from(text)}}];
        const place = {sheetName: worksheet.name, localSheetId: model.sheets.indexOf(worksheet)};
        model.definedNames = lazy.Queries.followName(model.definedNames || [], text, table, query, place);
      });
    });
  }

  relsOfTable({preserved, keep, query}) {
    if (query) return query.rels;
    return (preserved && !(keep && keep.isForeign) && preserved.rels) || [];
  }

  tableXml(xml, table) {
    const {preserved, columns = []} = table;
    const all = columns.map(({preserved: text}) => text);
    const {own, isForeign} = table.keep || {};
    if (isForeign || (!preserved && !all.some(Boolean))) return xml;
    const ids = idsOf(columns);
    const {fields} = table.query || {};
    const hasQuery = this.relsOfTable(table).some(isQuery);
    const uniqueNames = new Set(all.map(text => text && lazy.Xml.rootOf(text).attributes.get('uniqueName')));
    const items = all.map((text, i) => {
      const {attributes, name, open, close, isEmpty} = lazy.Xml.rootOf(text || '<tableColumn/>');
      const mine = new Map(attributes);
      mine.set('id', String(ids[i]));
      if (hasQuery) {
        if (!mine.has('uniqueName')) mine.set('uniqueName', uniqueNames.has(`${ids[i]}`) ? `New${ids[i]}` : `${ids[i]}`);
        if (fields[i] !== undefined) mine.set('queryTableFieldId', String(fields[i]));
      }
      return lazy.Xml.tagOf(name, mine, isEmpty ? '' : text.slice(open, close));
    });
    let elements = ((preserved && preserved.elements) || []).concat(`<tableColumns>${items.join('')}</tableColumns>`);
    if (!this.model.useStyles) elements = elements.map(text => text.replace(FORMATS, ''));
    if (table.totalsRow) {
      elements = elements.map(text => text.replace(/^(<table\b[^>]*?) totalsRowShown="[^"]*"/, '$1'));
    }
    if (!hasQuery) {
      elements = elements.map(text => text.replace(/ (?:tableType="queryTable"|queryTableFieldId="\d+")/g, ''));
    }
    const now = this._follow(elements, own).filter(text => {
      // a sort of cells that the table does not have now
      const node = lazy.Xml.rootOf(text);
      if (node.local !== 'sortState') return true;
      const [range, sort] = [table.tableRef, node.attributes.get('ref')].map(ref => lazy.colCache.decode(ref || 'A1'));
      const [inner, outer] = [sort, range];
      return (
        (inner.top || inner.row) >= outer.top &&
        (inner.bottom || inner.row) <= outer.bottom &&
        (inner.left || inner.col) >= outer.left &&
        (inner.right || inner.col) <= outer.right
      );
    });
    return merge(xml, now, rules.table);
  }

  _follow(elements, own) {
    if (!own) return elements;
    return elements.map(xml => lazy.Follow.followSheet(xml, own, this.references)).filter(Boolean);
  }

  // -------------------------------------------------------------------------------------------
  // sheets

  // After the notes of a sheet are known
  prepareNotes(worksheet) {
    const {keep, preserved, comments, name} = worksheet;
    if (!keep) return;
    const {own, isCopy, isForeign, vml} = keep;
    const notes = new Map();
    Object.keys(preserved.notes || {}).forEach(ref => {
      const now = lazy.Moves.moveReference(ref, own.cellMoves);
      if (now) notes.set(now, {ref, ...preserved.notes[ref]});
    });
    const places = new Map();
    let hadThreads = 0;
    const hasThreads = !!(preserved.threads || []).length;
    notes.forEach(({uid}) => hasThreads && uid && hadThreads++);
    comments.forEach(comment => {
      const note = notes.get(comment.ref);
      if (!note) return;
      const kept = {};
      const isSame = lazy.Notes.textOf(comment.note) === note.text;
      const isThread = /^tc=/.test(note.author || '');
      if (isSame && note.more) kept.more = note.more;
      if (isSame && note.uid && !(isThread && isForeign)) {
        kept.uid = isCopy ? lazy.Notes.otherId(note.uid, String(worksheet.id)) : note.uid;
        places.set(note.uid, {ref: comment.ref, uid: kept.uid});
      }
      if (isThread) kept.author = kept.uid ? `tc=${kept.uid}` : '';
      const look = lazy.Notes.lookOf(comment.note);
      if (note.shape && (look === note.look || look === lazy.Notes.lookOf())) {
        const from = lazy.colCache.decodeAddress(note.ref);
        kept.shape = note.ref === comment.ref ? note.shape : lazy.Notes.moveShape(note.shape, from, comment.refAddress);
      } else if (note.shape) {
        kept.color = lazy.Xml.rootOf(note.shape).attributes.get('fillcolor');
      }
      comment.kept = kept;
    });
    (preserved.threads || []).forEach(rel => {
      const data = isForeign ? undefined : lazy.Notes.followThreads(lazy.Xml.toData(rel.part.data), places);
      if (data) keep.rels = keep.rels.concat({...rel, part: {...rel.part, data}});
      else this.warnings.add('comments.gone', name);
    });
    if (hadThreads > places.size && places.size) this.warnings.add('comments.gone', name, hadThreads - places.size);
    keep.hasShapes =
      !!(vml && (vml.shapes || []).length) || comments.some(({kept}) => kept && (kept.shape || kept.color));
  }

  vmlOf(worksheet, xml) {
    const {keep, comments} = worksheet;
    if (!keep || !keep.hasShapes) return xml;
    const {own} = keep;
    const vml = keep.vml || {};
    const {moves} = own;
    let shapes = vml.shapes || [];
    if (!this.references.isSame) {
      shapes = shapes.map(({id, xml: shape}) => {
        const place = own.controls && own.controls.get(+(/\d+$/.exec(id) || [])[0]);
        const text = moves.length ? moveControl(shape, moves, place) : shape;
        return {id, xml: this._replace(text, LINKED_SHAPES, own)};
      });
    }
    return lazy.Notes.writeShapes(
      xml,
      comments.map(({kept = {}}) => kept),
      {...vml, shapes}
    );
  }

  // Excel changes all the sheets that are selected. So they stay so only if the one that opens first
  // is one of them, and nobody says which are
  _hasTabs() {
    if (this.hasTabs === undefined) {
      const {sheetList, worksheets, views} = this.model;
      const [{activeTab = 0} = {}] = views || [];
      const {keep, preserved} = (sheetList || worksheets)[activeTab] || {};
      const isSelected =
        keep && !keep.isCopy && !keep.isForeign && (preserved.elements || []).some(xml => TAB.test(xml));
      this.hasTabs = !!isSelected && !worksheets.some(({views: own}) => (own || []).some(view => view.tabSelected));
    }
    return this.hasTabs;
  }

  elementsOf({keep, preserved}, styles) {
    let elements = preserved.elements || [];
    const {own, isCopy, isForeign, lost} = keep;
    if (isForeign) {
      elements = elements.filter(xml => !xml.startsWith('<customSheetViews'));
    }
    if (isForeign || !styles) elements = elements.map(xml => xml.replace(FORMATS, ''));
    if (isCopy || isForeign || !this._hasTabs()) elements = elements.map(xml => xml.replace(TAB, '$1'));
    if (isCopy) elements = elements.map(xml => xml.replace(/ xr\d*:uid="[^"]*"/g, ''));
    elements = elements.map(xml => lazy.Follow.withoutRels(xml, lost)).filter(Boolean);
    if (preserved.phoneticFont && styles) {
      elements = elements.map(xml =>
        xml.startsWith('<phoneticPr')
          ? xml.replace(/ fontId="\d+"/, () => ` fontId="${styles.addFont(preserved.phoneticFont)}"`)
          : xml
      );
    }
    return this._follow(elements, own);
  }

  workbookElements() {
    const elements = this.preserved.elements || [];
    const {worksheets} = this.model;
    const [first] = worksheets;
    return elements
      .map(xml => lazy.Follow.withoutRels(xml, this.lostCaches))
      .filter(Boolean)
      .map(xml => {
        if (!xml.startsWith('<customWorkbookViews') || !first) return xml;
        const list = this.model.sheetList || worksheets;
        const ids = new Map(list.map(({id}) => [`${id}`, `${id}`]));
        // a sheet of the file that is no worksheet has another number if a new worksheet took its own
        list.forEach(({id, oldId}) => oldId && ids.set(`${oldId}`, `${id}`));
        return lazy.Follow.change(xml, (_node, attributes) => {
          const id = attributes.get('activeSheetId');
          if (id !== undefined && ids.get(id) !== id) attributes.set('activeSheetId', ids.get(id) || `${first.id}`);
          return undefined;
        });
      });
  }

  // The rels of the package itself
  rootRels() {
    return (this.preserved.rootRels || []).filter(({Type}) => {
      const isRibbon = /\/ui\/(?:extensibility|userCustomization)$/i.test(Type);
      if (!isRibbon || this.hasMacros || !this.preserved.macros) return true;
      this.warnings.add('ribbon.xlsx');
      return false;
    });
  }

  // the last file can have others
  _warnOfFormulas(list) {
    for (let i = list.length - 1; i >= 0; i--) if (list[i].formulas) list.splice(i, 1);
    if (this.lostFormulas) this.lostFormulas.warn(this.warnings);
  }

  prepareParts(model) {
    prepareParts(model);
  }

  finish() {
    const {workbook} = this;
    if (!workbook.warnings) workbook.warnings = [];
    if (this.preserved.goneSheets) this._warnOfFormulas(workbook.warnings);
    lazy.Warnings.addAll(workbook.warnings, this.warnings.list);
  }
}

// ---------------------------------------------------------------------------------------------

// the names of the parts that the rest of the code writes
const namesOf = model => [
  '[Content_Types].xml',
  '_rels/.rels',
  'docProps/app.xml',
  'docProps/core.xml',
  'xl/workbook.xml',
  'xl/_rels/workbook.xml.rels',
  'xl/styles.xml',
  'xl/sharedStrings.xml',
  ...(model.metadata.length ? ['xl/metadata.xml'] : []),
  ...(model.cellPictures.hasNewRels ? ['xl/richData/richValueRel.xml'] : []),
  ...(model.cellPictures.isOwn
    ? ['rdrichvalue', 'rdrichvaluestructure', 'rdRichValueTypes'].map(name => `xl/richData/${name}.xml`)
    : []),
  'xl/theme/theme1.xml',
  ...Object.keys(model.themes || {}).map(name => `xl/theme/${name}.xml`),
  ...model.worksheets.map(({id}) => `xl/worksheets/sheet${id}.xml`),
  ...model.worksheets.map(({id}) => `xl/drawings/vmlDrawing${id}.vml`),
  ...model.worksheets.map(({id}) => `xl/comments${id}.xml`),
  ...model.drawings.map(({name}) => `xl/drawings/${name}.xml`),
  ...model.charts.map(({name}) => `xl/charts/${name}`),
  ...model.tables.map(({target}) => `xl/tables/${target}`),
  ...model.media.map(({name, extension}) => `xl/media/${name}.${extension}`),
  ...((model.pivotTables || []).length
    ? [
        'xl/pivotCache/pivotCacheRecords1.xml',
        'xl/pivotCache/pivotCacheDefinition1.xml',
        'xl/pivotTables/pivotTable1.xml',
      ]
    : []),
];

// The sheets in their order, with those of the file that are no worksheets
const withOtherSheets = (worksheets, others) => {
  const list = worksheets.slice();
  const names = new Set(worksheets.map(({name}) => name.toLowerCase()));
  const ids = new Set(worksheets.map(({id}) => id));
  others.forEach(({id, name, state, after, part, Type, names: definedNames}) => {
    let ownName = name;
    for (let n = 2; names.has(ownName.toLowerCase()); n++) {
      const end = ` (${n})`;
      ownName = name.slice(0, 31 - end.length) + end;
    }
    names.add(ownName.toLowerCase());
    let ownId = id;
    if (!ownId || ids.has(ownId)) ownId = Math.max(0, ...ids) + 1;
    ids.add(ownId);
    let at = 0;
    list.forEach((sheet, i) => {
      if (sheet.chartsheet ? at === i : after.includes(sheet.id)) at = i + 1;
    });
    const type = Type || RelType.Chartsheet;
    list.splice(at, 0, {id: ownId, oldId: id, name: ownName, state, chartsheet: part, Type: type, definedNames});
  });
  return list;
};

// Excel does not open a file with a name of a sheet that is not there, or without its active sheet.
// Gives the names of the sheets and the defined names that are gone
const withoutSheets = (model, gone) => {
  const names = new Set(gone.map(({name}) => name.toLowerCase()));
  const {definedNames} = model;
  model.worksheets.forEach(({name}) => names.delete(name.toLowerCase()));
  // Excel repairs a file with a name of a sheet that is not there
  const stays = ({ranges = [], formula}) =>
    ![formula || '', ...ranges].some(text => lazy.DefinedNameXform.sheetsOf(text).some(name => names.has(name)));
  model.definedNames = model.definedNames.filter(stays);
  (model.sheetList || []).forEach(sheet => {
    if (sheet.definedNames) sheet.definedNames = sheet.definedNames.filter(stays);
  });
  const last = (model.sheetList || model.worksheets).length - 1;
  model.views = (model.views || []).map(view => ({
    ...view,
    ...(view.activeTab > last && {activeTab: Math.max(0, last)}),
    ...(view.firstSheet > last && {firstSheet: 0}),
  }));
  const isIn = new Set(model.definedNames);
  return {
    sheets: [...names],
    names: definedNames
      .filter(name => !isIn.has(name))
      .map(({name, localSheetId}) => ({name, sheetName: (model.worksheets[localSheetId] || {}).name})),
  };
};

// Before the worksheets are prepared
const prepareWorkbook = (model, options, workbook) => {
  const {preserved} = model;
  const plan = new Plan(model, options, workbook);
  model.plan = plan;
  const created = (model.chartsheets || []).map(sheet => ({...sheet, ...sheet.options, part: {}}));
  if (created.length) {
    model.sheetList = withOtherSheets(model.worksheets, created);
    model.ownChartsheets = created;
  }
  if (!preserved) return;
  const {macros, chartsheets = [], styles, codeName, phonetics} = preserved;
  const others = chartsheets.filter(({kind}) => !kind || options.macros);
  if (others.length) model.sheetList = withOtherSheets(model.worksheets, [...others, ...created]);
  let gone = {sheets: [], names: []};
  if (others.length < chartsheets.length) {
    plan.warnings.add('sheets.xlsx', undefined, chartsheets.length - others.length);
    gone = withoutSheets(
      model,
      chartsheets.filter(sheet => !others.includes(sheet))
    );
  }
  if (preserved.goneSheets) plan.lostFormulas = lazy.LostFormulas.LostFormulas.of(model, gone);
  if (phonetics) model.phonetics = lazy.Cells.phoneticsOf(phonetics, model.useStyles && model.styles);
  if (styles && styles.dxfs && model.useStyles) model.styles.useDxfs(styles.dxfs);
  if (macros && !options.macros) plan.warnings.add('macros.xlsx');
  if (options.macros && (macros || codeName)) {
    model.macros = macros;
    model.properties = Object.assign({}, model.properties, {codeName});
    // the macros of a sheet find it by this name, so a copy cannot have it
    const codeNames = new Set([(codeName || '').toLowerCase()]);
    model.worksheets.forEach(worksheet => {
      const {codeName: own} = worksheet.preserved || {};
      if (!own || codeNames.has(own.toLowerCase())) return;
      codeNames.add(own.toLowerCase());
      worksheet.codeName = own;
    });
  }
};

// After the worksheets are prepared, when all the other names are known
const prepareParts = model => {
  const {preserved = {}, macros, plan} = model;
  const {sheets} = plan;
  const {externalLinks = [], pivotCaches = []} = preserved;
  const others = (model.sheetList || []).filter(({chartsheet}) => chartsheet);
  const {metadata, metadataPart} = plan;
  model.cellPictures.addToKept(plan);
  if (model.cellPictures.lost) plan.warnings.add('cellPictures', undefined, model.cellPictures.lost);
  if (metadata && metadata.isChanged) plan.changed.set(plan.partOf(metadataPart), Buffer.from(metadata.xml));

  const parts = new PreservedParts(model, plan);
  sheets.forEach(sheet => parts.addSheet(sheet));
  model.tables.forEach(table => parts.addTable(table));
  sheets.forEach(sheet => {
    sheet.keep.elements = plan.elementsOf(sheet, model.useStyles && model.styles);
  });
  // [{Type, Target, sheet}]. The workbook gives an id to those without one
  const rels = others.map(sheet => ({...parts.addToWorkbook({Type: sheet.Type, part: sheet.chartsheet}), sheet}));
  externalLinks.forEach(part => rels.push(parts.addToWorkbook({Type: RelType.ExternalLink, part})));
  if (macros) rels.push(parts.addToWorkbook({Type: RelType.VbaProject, part: macros}));
  (preserved.rels || [])
    .filter(rel => !plan.lostCaches.has(rel.Id) && !plan.isIdle(rel))
    .forEach(rel => rels.push(parts.addToWorkbook(rel)));
  // the data of the pivot tables that are there
  pivotCaches.forEach(({part, isAlone}) => isAlone && plan.cacheIdOf(part) && parts.add(plan.partOf(part)));
  model.pivotCaches = [];
  (plan.cacheIds || []).forEach((cacheId, part) => {
    if (!parts.written.has(part)) return;
    const cache = {cacheId};
    model.pivotCaches.push(cache);
    rels.push({...parts.addToWorkbook({Type: RelType.PivotCacheDefinition, part}), cache});
  });
  model.rootRels = plan
    .rootRels()
    .map(({Id, Type, Target, TargetMode, part}) =>
      part ? {Id, Type, Target: parts.add(part)} : {Id, Type, Target, TargetMode}
    );
  const {theme} = preserved;
  if (theme && theme.xml === themeOf(model)) model.themeRels = parts.rels(theme.rels, 'xl/theme/theme1.xml');
  model.preservedParts = parts.parts;
  model.mediaTypes = parts.mediaTypes;
  model.preservedRels = rels;
  plan.finish();
};

module.exports = {prepareWorkbook, merge, rules};
