// An .xlsb is the package of an .xlsx or .xlsm where most parts of the workbook are records instead of XML. All others,
// like the drawings, charts, pictures and macros, are the same. So here each of these parts becomes the XML that Excel
// would write for it, and then the file is read as any other. See [MS-XLSB] of Microsoft
const {BadRecord} = require('./records');
const {Formulas} = require('./formula');
const {readStyles} = require('./styles');
const {readStrings, readComments} = require('./texts');
const {readWorkbook, workbookXml, readLink} = require('./workbook');
const {readTables, tableXml, singleCellsXml} = require('./tables');
const {readSheet} = require('./sheet');
const {readMetadata} = require('./metadata');
const PartNames = require('../xlsx/part-names');
const {relsNameOf} = require('../xlsx/targets');
const {isLimit} = require('../engine/limits');

const {RELS, TYPES, REL, OVERRIDE, attribute, setAttribute, relative, keyOf} = PartNames;

const SPREADSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const EXCEL = 'application/vnd.ms-excel.';
const BINARY_BOOK = `${EXCEL}sheet.binary.macroEnabled.main`;
const PRINTER = `${SPREADSHEET}printerSettings`;

// what a part becomes, by the end of the type of its rel in small letters
const KINDS = {
  worksheet: `${SPREADSHEET}worksheet+xml`,
  chartsheet: `${SPREADSHEET}chartsheet+xml`,
  dialogsheet: `${SPREADSHEET}dialogsheet+xml`,
  xlmacrosheet: `${EXCEL}macrosheet+xml`,
  xlintlmacrosheet: `${EXCEL}intlmacrosheet+xml`,
  styles: `${SPREADSHEET}styles+xml`,
  sharedstrings: `${SPREADSHEET}sharedStrings+xml`,
  sheetmetadata: `${SPREADSHEET}sheetMetadata+xml`,
  externallink: `${SPREADSHEET}externalLink+xml`,
  table: `${SPREADSHEET}table+xml`,
  tablesinglecells: `${SPREADSHEET}tableSingleCells+xml`,
  comments: `${SPREADSHEET}comments+xml`,
};
// these are not read: the key of the warning, or none for what Excel makes again
const DROPPED = {
  calcchain: undefined,
  xlbinaryindex: undefined,
  wssortmap: undefined,
  volatiledependencies: undefined,
  pivottable: 'pivotTables',
  pivotcachedefinition: undefined,
  pivotcacherecords: undefined,
  querytable: 'queryTables',
  connections: 'queryTables',
  slicer: 'slicers',
  slicercache: undefined,
  timeline: 'slicers',
  timelinecache: undefined,
  usernames: undefined,
  revisionheaders: 'sharedWorkbook',
  revisionlog: undefined,
};
const SHEETS = {
  worksheet: 'worksheet',
  chartsheet: 'chartsheet',
  dialogsheet: 'dialogsheet',
  xlmacrosheet: 'macrosheet',
  xlintlmacrosheet: 'macrosheet',
};

const EMPTY_SHEET = '<worksheet/>';

const kindOf = type => type.slice(type.lastIndexOf('/') + 1).toLowerCase();
// BrtBeginBook: the number 131, and no more bytes
const isBook = bytes => bytes.length > 2 && bytes[0] === 0x83 && bytes[1] === 1 && bytes[2] === 0;
const isXml = bytes => bytes[0] === 0x3c || (bytes[0] === 0xef && bytes[1] === 0xbb);

class Package {
  constructor(files, get) {
    this.finder = new PartNames.Finder(files);
    this.files = files;
    this.get = get;
    this.names = new Map();
    this.contents = new Map();
    this.removed = new Set();
    this.types = new Map();
    this.lost = [];
    this.failed = [];
    this.taken = new Set(files.map(keyOf));
    this.rels = new Map();
  }

  // [{Id, Type, kind, part}] of a part, or of the package
  async relsOf(part) {
    if (this.rels.has(part)) return this.rels.get(part);
    const name = part ? this.finder.relsOf(part) : this.finder.find(RELS);
    const list = [];
    if (name !== undefined) {
      ((await this.get(name)).toString().match(REL) || []).forEach(tag => {
        const [Id, Type = '', Target] = ['Id', 'Type', 'Target'].map(key => attribute(tag, key));
        if (Target === undefined || attribute(tag, 'TargetMode') === 'External') return;
        const target = this.finder.target(part, Target);
        if (target) list.push({Id, Type, kind: kindOf(Type), part: target});
      });
    }
    this.rels.set(part, list);
    return list;
  }

  lose(feature, worksheet) {
    const known = this.lost.find(item => item[0] === feature && item[1] === worksheet);
    if (known) known[2]++;
    else this.lost.push([feature, worksheet, 1]);
  }

  nameOf(part) {
    return this.names.get(part) || part;
  }

  newName(part) {
    const start = part.replace(/\.bin$/i, '');
    let name = `${start}.xml`;
    for (let n = 1; this.taken.has(keyOf(name)); n++) name = `${start}_${n}.xml`;
    this.taken.add(keyOf(name));
    return name;
  }

  // `convert` gives the XML, a text or a list of Buffers. A part that is damaged becomes an empty one, and the error is
  // for the one who reads it
  async convert(part, type, convert) {
    if (this.types.has(part)) return;
    const name = this.newName(part);
    this.names.set(part, name);
    this.types.set(part, type);
    let content = '';
    try {
      const bytes = await this.get(part);
      // some programs leave a few of the parts in XML
      content = isXml(bytes) ? bytes : convert(bytes);
    } catch (error) {
      if (isLimit(error)) throw error;
      this.failed.push([name, error]);
      content = '';
    }
    if (Array.isArray(content))
      content = content.length === 1 ? content[0] : Buffer.concat(content);
    this.contents.set(name, Buffer.isBuffer(content) ? content : Buffer.from(content));
  }

  remove(part) {
    this.removed.add(part);
    const rels = this.finder.relsOf(part);
    if (rels !== undefined) this.removed.add(rels);
  }

  // the rels and the list of types say the new names
  async rename() {
    const sources = new Map(this.files.map(part => [keyOf(relsNameOf(part)), part]));
    for (const rels of this.files.filter(name => /(?:^|\/)_rels\/[^/]*\.rels$/.test(keyOf(name)))) {
      const base = keyOf(rels) === RELS ? '' : sources.get(keyOf(rels));
      if (base === undefined || this.removed.has(rels)) continue;
      const newBase = this.nameOf(base);
      const text = (await this.get(rels)).toString();
      const newText = text.replace(REL, tag => {
        const Target = attribute(tag, 'Target');
        if (Target === undefined || attribute(tag, 'TargetMode') === 'External') return tag;
        const part = this.finder.target(base, Target);
        if (part && this.removed.has(part)) return '';
        if (!part || !this.names.has(part)) return tag;
        return setAttribute(tag, 'Target', relative(newBase, this.nameOf(part)));
      });
      const newRels = base ? relsNameOf(newBase) : rels;
      if (newRels !== rels) this.names.set(rels, newRels);
      if (newText !== text) this.contents.set(newRels, Buffer.from(newText));
    }
    const list = this.finder.find(TYPES);
    if (list === undefined) return;
    const left = new Map(this.types);
    const text = (await this.get(list))
      .toString()
      .replace(OVERRIDE, tag => {
        const part = this.finder.find((attribute(tag, 'PartName') || '').replace(/^\//, ''));
        if (this.removed.has(part)) return '';
        const type = left.get(part);
        if (!type) return tag;
        left.delete(part);
        return setAttribute(
          setAttribute(tag, 'PartName', `/${this.nameOf(part)}`),
          'ContentType',
          type
        );
      })
      .replace(`"${BINARY_BOOK}"`, `"${PRINTER}"`);
    const others = [...left].map(
      ([part, type]) =>
        `<Override PartName="/${this.nameOf(part).replace(/&/g, '&amp;')}" ContentType="${type}"/>`
    );
    this.contents.set(
      this.nameOf(list),
      Buffer.from(text.replace(/<\/(?:\w+:)?Types\s*>/, end => others.join('') + end))
    );
  }
}

const findBook = async pack => {
  const {part} = (await pack.relsOf('')).find(({kind}) => kind === 'officedocument') || {};
  const name = part || pack.files.find(file => /(?:^|\/)workbook\.bin$/i.test(file));
  if (name === undefined) return {};
  const bytes = await pack.get(name);
  return isBook(bytes) ? {name, bytes} : {};
};

/* How an .xlsb becomes an .xlsx, or undefined if it is not one:
    names, contents, original   as in ../xlsx/part-names.js
    removed   a Set of the parts that nobody needs
    failed    [[new name, error]] of those that are damaged
    lost      [[key of ../xlsx/keep/warning-texts.js, sheet, count]]
   `files` are the names in the zip, and `get(name)` gives a promise of the bytes of one. If there is a list `only`, the
   worksheets with other names are empty */
const convert = async (files, get, only) => {
  const pack = new Package(files, get);
  const {name: bookPart, bytes} = await findBook(pack);
  if (bookPart === undefined) return undefined;
  const book = readWorkbook(bytes);
  const bookRels = await pack.relsOf(bookPart);
  const byId = new Map(bookRels.map(rel => [rel.Id, rel]));
  const partsOf = kind => bookRels.filter(rel => rel.kind === kind).map(({part}) => part);

  const formulas = new Formulas();
  Object.assign(formulas, {
    sheets: book.sheets.map(({name}) => name),
    names: book.names,
    books: book.books,
    references: book.references,
  });

  const styles = {fonts: [], looks: []};
  for (const part of partsOf('styles')) {
    await pack.convert(part, KINDS.styles, data => {
      Object.assign(styles, readStyles(data));
      return styles.xml;
    });
  }
  if (styles.hasSlicerStyles) pack.lose('slicers');

  for (const link of book.books.filter(({kind}) => kind === 'external')) {
    const {part} = byId.get(link.relId) || {};
    if (part) {
      await pack.convert(part, KINDS.externallink, data => {
        const {xml, sheets, names} = readLink(data);
        Object.assign(link, {sheets, names});
        return xml;
      });
    }
  }

  // the tables first, because the formulas say only their numbers
  const sheets = book.sheets
    .map(({name, relId}) => ({name, ...byId.get(relId)}))
    .filter(({part}) => part);
  const tables = new Map();
  for (const {part} of sheets) {
    for (const rel of await pack.relsOf(part)) {
      if (rel.kind !== 'table' || tables.has(rel.part)) continue;
      try {
        const data = await get(rel.part);
        const [table] = isXml(data) ? [] : readTables(data);
        if (table)
          formulas.tables.set(table.id, {
            name: table.name,
            columns: table.columns.map(({name}) => name),
          });
        tables.set(rel.part, table);
      } catch (error) {
        // `convert` finds the same one
        if (!(error instanceof BadRecord)) throw error;
      }
    }
  }

  formulas.isMacro = false;
  for (const {name, kind, part} of sheets) {
    const isEmpty = only && SHEETS[kind] === 'worksheet' && !only.includes(name);
    const onLost = feature => {
      if (!isEmpty) pack.lose(feature, name);
    };
    const context = {
      formulas,
      fonts: styles.fonts,
      looks: styles.looks,
      onLost,
    };
    if (SHEETS[kind]) {
      formulas.isMacro = SHEETS[kind] === 'macrosheet';
      await pack.convert(part, KINDS[kind], data =>
        isEmpty ? EMPTY_SHEET : readSheet(data, SHEETS[kind], context)
      );

      formulas.isMacro = false;
    }
    for (const rel of await pack.relsOf(part)) {
      if (rel.kind === 'comments') {
        await pack.convert(rel.part, KINDS.comments, data => readComments(data, styles.fonts));
      } else if (rel.kind === 'table') {
        const table = tables.get(rel.part);
        await pack.convert(rel.part, KINDS.table, data =>
          tableXml(table || readTables(data)[0], context)
        );
      } else if (rel.kind === 'tablesinglecells') {
        await pack.convert(rel.part, KINDS.tablesinglecells, data =>
          singleCellsXml(readTables(data))
        );
      } else if (rel.kind in DROPPED) {
        if (DROPPED[rel.kind]) onLost(DROPPED[rel.kind]);
        await drop(pack, rel.part);
      }
    }
  }
  for (const {kind, part} of bookRels) {
    if (kind === 'sharedstrings') {
      await pack.convert(part, KINDS.sharedstrings, data => readStrings(data, styles.fonts));
    } else if (kind === 'sheetmetadata') {
      await pack.convert(part, KINDS.sheetmetadata, data =>
        readMetadata(data, feature => pack.lose(feature))
      );
    } else if (kind in DROPPED) {
      if (DROPPED[kind]) pack.lose(DROPPED[kind]);
      await drop(pack, part);
    }
  }
  book.caches = book.caches.filter(
    ({relId}) => byId.has(relId) && !pack.removed.has(byId.get(relId).part)
  );

  const isMacro = bookRels.some(({kind}) =>
    /^(?:vbaproject|dialogsheet|xl(?:intl)?macrosheet)$/.test(kind)
  );
  const bookType = isMacro ? `${EXCEL}sheet.macroEnabled` : `${SPREADSHEET}sheet`;
  await pack.convert(bookPart, `${bookType}.main+xml`, () =>
    workbookXml(book, formulas, {lostName: () => pack.lose('names')})
  );
  await pack.rename();

  const {names, contents, removed, lost, failed} = pack;
  const old = new Map([...names].map(([from, to]) => [to, from]));
  return {
    names,
    contents,
    removed,
    failed,
    lost,
    original: name => old.get(name) || name,
  };
};

// a part that nobody else has, and those that only it has
const drop = async (pack, part) => {
  if (pack.removed.has(part)) return;
  pack.remove(part);
  for (const rel of await pack.relsOf(part)) if (rel.kind in DROPPED) await drop(pack, rel.part);
};

module.exports = {convert, BadRecord};
