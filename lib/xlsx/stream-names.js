// Which part of a file is which, for WorkbookReader. The parts of a stream come one after the other, and
// what says their kind (see part-names.js) may come after them
const {keyOf, readRels, readTypes, BOOK_TYPE, kindFrom, KINDS, RELS, TYPES, BOOK} = require('./part-names');
const lazy = require('../utils/lazy')({
  PreserveRead: () => require('./preserve-read'),
});

const TYPE_KINDS = [
  [BOOK_TYPE, 'book'],
  [/spreadsheetml\.worksheet\+xml$/i, 'sheet'],
  [/spreadsheetml\.sharedStrings\+xml$/i, 'strings'],
  [/spreadsheetml\.styles\+xml$/i, 'styles'],
];
const SHEET = /xl\/worksheets\/sheet(\d+)[.]xml$/;
// what is never one of these if nobody says so. Nothing has to wait for it
const FOLDERS = [
  'activeX charts chartsheets ctrlProps customData dialogsheets diagrams drawings embeddings externalLinks',
  'macrosheets media model persons pivotCache pivotTables printerSettings queryTables revisions richData',
  'slicerCaches slicers tables theme threadedComments timelineCaches timelines webextensions',
];
const FILES = 'calcChain comments connections customProperty metadata volatileDependencies xmlMaps';
const listOf = text => text.replace(/ /g, '|');
const OTHERS = new RegExp(
  `^(?:(?:customXml|customUI|docProps|_xmlsignatures|package)/|xl/(?:(?:${listOf(FOLDERS.join(' '))})/|(?:${listOf(
    FILES
  )})\\d*\\.))`,
  'i'
);

class StreamNames {
  constructor() {
    this.kinds = new Map(); // by the rels of the workbook
    this.numbers = new Map();
  }

  readTypes(text) {
    this.types = readTypes(text);
  }

  readRoot(text) {
    const list = readRels(text);
    // it has no type of its own, so only this rel knows it
    this.hasRibbon = list.some(({Type = ''}) => Type.endsWith('/relationships/ui/extensibility'));
    const {Target} = list.find(({Type}) => kindFrom('root', Type) === 'book') || {};
    const path = Target && lazy.PreserveRead.resolveTarget('', Target.trim());
    if (path) this.book = keyOf(path);
  }

  // `rels` are those of the workbook, and `file` is their part
  readBook(rels, file) {
    this.hasBookRels = true;
    // the first rels may come later, and the places of the parts start at the workbook
    if (!this.book) this.book = keyOf(file).replace(/_rels\/([^/]*)\.rels$/, '$1');
    (rels || []).forEach(rel => {
      const kind = kindFrom('book', rel.Type);
      const path = this.pathOf(rel);
      if (path && ['sheet', 'strings', 'styles'].includes(kind)) this.kinds.set(path, kind);
    });
  }

  // the part that a rel of the workbook goes to, see `keyOf`
  pathOf({Target, TargetMode}) {
    if (!Target || TargetMode === 'External') return undefined;
    const path = lazy.PreserveRead.resolveTarget(this.book || BOOK, Target.trim());
    return path && keyOf(path);
  }

  // book, bookRels, sheet, sheetRels, strings, styles, root, types, other, or undefined if nobody knows it
  // yet
  kindOf(file) {
    const name = file.replace(/^\//, '');
    const lower = keyOf(name);
    if (lower === RELS) return 'root';
    if (lower === TYPES.toLowerCase()) return 'types';
    const [, folder, source] = /^(.*?)_rels\/([^/]*)\.rels$/.exec(lower) || [];
    if (source) {
      const kind = this.kindOf(folder + source);
      return kind && ({book: 'bookRels', sheet: 'sheetRels'}[kind] || 'other');
    }
    if (lower === this.book) return 'book';
    if (this.kinds.has(lower)) return this.kinds.get(lower);
    const type = this.types && this.types.get(lower);
    const [, byType] = (type && TYPE_KINDS.find(([pattern]) => pattern.test(type))) || [];
    // the rels say which one it is
    if (byType && !(byType === 'book' && this.book) && !(byType !== 'sheet' && this._has(byType))) return byType;
    if (SHEET.test(name)) return 'sheet';
    const usual = ['book', 'strings', 'styles'].find(kind => KINDS[kind].isUsual(name));
    if (usual) return (usual === 'book' ? this.book : this._has(usual)) ? 'other' : usual;
    if (type || OTHERS.test(name) || !/\.xml$/i.test(name)) return 'other';
    return this.hasBookRels && this.book ? 'other' : undefined;
  }

  _has(kind) {
    return [...this.kinds.values()].includes(kind);
  }

  // The number that a sheet has as long as the workbook does not say its id
  numberOf(name) {
    const [, number] = SHEET.exec(name) || [];
    if (number) return number;
    if (!this.numbers.has(name)) this.numbers.set(name, `${1e6 + this.numbers.size}`);
    return this.numbers.get(name);
  }
}

module.exports = StreamNames;
