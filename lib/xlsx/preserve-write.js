// Puts what preserve-read.js found back into a file. Only what a sheet or the workbook still uses is
// written. The models are not changed, for the user may write them again.
const utils = require('../utils/utils');
const RelType = require('./rel-type');
const {relsNameOf} = require('./preserve-read');

const MACRO_TYPES = {
  xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  xltm: 'application/vnd.ms-excel.template.macroEnabled.main+xml',
  xlam: 'application/vnd.ms-excel.addin.macroEnabled.main+xml',
};
const MAIN_TYPE = Symbol('main content type');

// The options of `write` for a file name. The type of the content must fit the name, or Excel does
// not open the file
const optionsFor = (filename, options) => {
  const [, extension] = /\.(xls[xm]|xlt[xm]|xlam)$/i.exec(String(filename)) || [];
  if (!extension) return options;
  const type = MACRO_TYPES[extension.toLowerCase()];
  const {macros} = options || {};
  if (type) return Object.assign({}, options, {macros: macros === undefined || !!macros, [MAIN_TYPE]: type});
  if (macros) throw new Error(`Excel does not open a .${extension} file with macros. Use a name that ends with .xlsm`);
  return options;
};

// JSON.parse makes this of a Buffer
const toData = data => (data && data.type === 'Buffer' && !Buffer.isBuffer(data) ? Buffer.from(data.data) : data);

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
const LINKED_TEXT = /(\stextlink=)"([^"]+)"/g;
// with a limit, or a long text with no name in it takes minutes
const SHEET = /'((?:[^']|''){1,255})'!|([^\s'"!(),;:*+\-/^&=<>[\]{}#]{1,255})!/g;

// Follows the sheets that have another name than in the file they come from
class SheetNames {
  constructor(worksheets, preserved) {
    this.origins = new Map();
    this.names = new Map();
    worksheets.forEach(({name, preserved: own}) => {
      this.names.set(name.toLowerCase(), name);
      const origin = own && own.sheetName;
      if (origin === undefined) return;
      const key = origin.toLowerCase();
      // of two copies, the one that has the name still
      if (!this.origins.has(key) || name === origin) this.origins.set(key, name);
    });
    const {sheetNames = []} = preserved || {};
    this.isSame =
      !!preserved &&
      sheetNames.every(name => this.origins.get(name.toLowerCase()) === name) &&
      worksheets.every(({name, preserved: own}) => !own || own.sheetName === undefined || own.sheetName === name);
  }

  find(name, own) {
    const key = name.toLowerCase();
    if (own && own.origin !== undefined && own.origin.toLowerCase() === key) return own.name;
    return this.origins.get(key) || this.names.get(key);
  }

  formula(text, own) {
    let isLost = false;
    const result = text.replace(SHEET, (all, quoted, plain, at) => {
      const name = quoted === undefined ? plain : quoted.replace(/''/g, "'");
      // of another workbook, an error, or a range of sheets
      if (/[[\]:]/.test(name) || (plain && at && ']#:'.includes(text[at - 1]))) return all;
      const now = this.find(name, own);
      if (now === undefined) isLost = true;
      if (now === undefined || now.toLowerCase() === name.toLowerCase()) return all;
      return `'${now.replace(/'/g, "''")}'!`;
    });
    // Excel does the same when a sheet is deleted
    return isLost ? '#REF!' : result;
  }

  _encoded(text, own) {
    const formula = utils.xmlDecode(text);
    const result = this.formula(formula, own);
    return result === formula ? text : utils.xmlEncode(result);
  }

  inShapes(xml, own) {
    if (this.isSame) return xml;
    return xml.replace(LINKED_TEXT, (_all, start, text) => `${start}"${this._encoded(text, own)}"`);
  }

  inPart({contentType, data}, own) {
    if (this.isSame) return data;
    const isShapes = /chartshapes\+xml|drawing\+xml/i.test(contentType);
    if (!isShapes && !/(drawingml\.chart|chartex)\+xml/i.test(contentType)) return data;
    const text = toData(data).toString();
    const result = isShapes
      ? this.inShapes(text, own)
      : text.replace(FORMULAS, (_all, start, _tag, formula) => start + this._encoded(formula, own));
    return result === text ? data : Buffer.from(result);
  }
}

class PreservedParts {
  constructor(model, taken) {
    this.media = new Map(model.media.map(medium => [medium, `xl/media/${medium.name}.${medium.extension}`]));
    this.taken = taken;
    this.counts = new Map();
    this.sheetNames = new SheetNames(model.worksheets, model.preserved);
    // [{name, contentType, data, rels}]
    this.parts = [];
    this.mediaTypes = new Map();
    this.written = new Map();
    this.owners = new Set();
  }

  // A name that nobody has, as near to the old one as possible
  _nameFor(name) {
    const known = /^((?:xl|customXml)\/(?:[\w-]+\/)*)([\w-]*?)(\d*)\.(\w{1,8})$/.exec(name);
    const isGood = known && known[2] && name.length < 200 && !/(^|\/)_rels\//i.test(name) && !/\.rels$/i.test(name);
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
  add(part, own, written) {
    const {medium, contentType} = part;
    if (medium && this.media.has(medium)) {
      const name = this.media.get(medium);
      this.mediaTypes.set(name, contentType);
      return name;
    }
    const known = written.get(part) || (/^image\//i.test(contentType) && this.written.get(part));
    if (known) return known;
    const name = this._nameFor(part.name);
    written.set(part, name);
    this.written.set(part, name);
    const data = medium ? toData(medium.buffer) : toData(this.sheetNames.inPart(part, own));
    const entry = {name, contentType, data};
    this.parts.push(entry);
    entry.rels = this.rels(part.rels || [], name, own, written);
    return name;
  }

  rels(rels, from, own, written) {
    return rels.map(({Id, Type, Target, TargetMode, part}) => {
      if (part) return {Id, Type, Target: relative(from, this.add(part, own, written))};
      return TargetMode ? {Id, Type, Target, TargetMode} : {Id, Type, Target};
    });
  }

  // The rels for the shapes in the drawing of a sheet
  addSheet({name, preserved, drawing}) {
    const own = {origin: preserved.sheetName, name};
    // A copy of a sheet needs charts of its own. Two sheets of a file may share a part
    const written = this.owners.has(preserved.drawing) ? new Map() : this.written;
    this.owners.add(preserved.drawing);
    drawing.anchors.forEach(anchor => {
      if (anchor.xml) anchor.xml = this.sheetNames.inShapes(anchor.xml, own);
    });
    drawing.rels.push(...this.rels(preserved.drawing.rels, `xl/drawings/${drawing.name}.xml`, own, written));
  }

  addToWorkbook(Type, part) {
    return {Type, Target: relative('xl/workbook.xml', this.add(part, undefined, this.written))};
  }
}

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
  'xl/metadata.xml',
  'xl/theme/theme1.xml',
  ...Object.keys(model.themes || {}).map(name => `xl/theme/${name}.xml`),
  ...model.worksheets.map(({id}) => `xl/worksheets/sheet${id}.xml`),
  ...model.drawings.map(({name}) => `xl/drawings/${name}.xml`),
  ...model.tables.map(({target}) => `xl/tables/${target}`),
  ...model.media.map(({name, extension}) => `xl/media/${name}.${extension}`),
  ...model.commentRefs.map(({commentName}) => `xl/${commentName}.xml`),
  ...model.commentRefs.map(({vmlDrawing}) => `xl/drawings/${vmlDrawing}.vml`),
  'xl/richData/richValueRel.xml',
  'xl/richData/rdrichvalue.xml',
  'xl/richData/rdrichvaluestructure.xml',
  'xl/richData/rdRichValueTypes.xml',
  'xl/pivotCache/pivotCacheRecords1.xml',
  'xl/pivotCache/pivotCacheDefinition1.xml',
  'xl/pivotTables/pivotTable1.xml',
];

// The sheets in their order, with the chart sheets of the file
const withChartsheets = (worksheets, chartsheets) => {
  const list = worksheets.slice();
  const names = new Set(worksheets.map(({name}) => name.toLowerCase()));
  const ids = new Set(worksheets.map(({id}) => id));
  chartsheets.forEach(({id, name, state, after, part}) => {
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
    list.splice(at, 0, {id: ownId, name: ownName, state, chartsheet: part});
  });
  return list;
};

// Before the worksheets are prepared
const prepareWorkbook = (model, options) => {
  const {preserved} = model;
  model.mainType = options[MAIN_TYPE] || (options.macros ? MACRO_TYPES.xlsm : undefined);
  if (preserved && preserved.chartsheets) {
    model.sheetList = withChartsheets(model.worksheets, preserved.chartsheets);
  }
  if (preserved && preserved.macros && options.macros) {
    model.macros = preserved.macros;
    model.properties = Object.assign({}, model.properties, {codeName: preserved.codeName});
    // the macros of a sheet find it by this name, so a copy cannot have it
    const codeNames = new Set([(preserved.codeName || '').toLowerCase()]);
    model.worksheets.forEach(worksheet => {
      const {codeName} = worksheet.preserved || {};
      if (!codeName || codeNames.has(codeName.toLowerCase())) return;
      codeNames.add(codeName.toLowerCase());
      worksheet.codeName = codeName;
    });
  }
};

// After the worksheets are prepared, when all the other names are known
const prepareParts = model => {
  const {preserved = {}, worksheets, macros} = model;
  const sheets = worksheets.filter(worksheet => worksheet.preserved && worksheet.preserved.drawing);
  const {externalLinks = []} = preserved;
  const chartsheets = (model.sheetList || []).filter(({chartsheet}) => chartsheet);
  if (!sheets.length && !macros && !externalLinks.length && !chartsheets.length) return;

  const parts = new PreservedParts(model, new Set(namesOf(model).map(name => name.toLowerCase())));
  sheets.forEach(sheet => parts.addSheet(sheet));
  model.preservedParts = parts.parts;
  model.mediaTypes = parts.mediaTypes;
  // [{Type, Target, sheet}]. The workbook gives them an id
  model.preservedRels = chartsheets.map(sheet => ({
    ...parts.addToWorkbook(RelType.Chartsheet, sheet.chartsheet),
    sheet,
  }));
  externalLinks.forEach(part => model.preservedRels.push(parts.addToWorkbook(RelType.ExternalLink, part)));
  if (macros) model.preservedRels.push(parts.addToWorkbook(RelType.VbaProject, macros));
};

module.exports = {optionsFor, prepareWorkbook, prepareParts, relsNameOf};
