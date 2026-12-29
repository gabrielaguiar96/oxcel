const fs = require('fs');
const path = require('path');
const {EventEmitter} = require('events');
const {Readable} = require('stream');
const {engine} = require('../../engine');
const {TextReader} = require('../../engine/js-stream');
const ZipInput = require('../zip-input');
const StreamBuf = require('../../utils/stream-buf');

const StyleManager = require('../../xlsx/xform/style/styles-xform');
const WorkbookXform = require('../../xlsx/xform/book/workbook-xform');
const RelationshipsXform = require('../../xlsx/xform/core/relationships-xform');

const {Damage, BOOK, BOOK_RELS, STRINGS, STYLES} = require('../../xlsx/damage');
const RelType = require('../../xlsx/rel-type');
const StreamNames = require('../../xlsx/stream-names');
const {keyOf} = require('../../xlsx/part-names');

const WorksheetReader = require('./worksheet-reader');
const HyperlinkReader = require('./hyperlink-reader');
const {readStrings} = require('./string-reader');

// There are many versions of the package `readable-stream`, and each has classes of its own
const isReadable = input =>
  input instanceof Readable ||
  input instanceof StreamBuf ||
  !!(input && input._readableState && typeof input.pipe === 'function' && typeof input.on === 'function');

// the first record of the workbook of an .xlsb
const BINARY = Buffer.from([0x83, 1, 0]);

class WorkbookReader extends EventEmitter {
  constructor(input, options = {}) {
    super();

    this.input = input;

    this.options = {
      worksheets: 'emit',
      sharedStrings: 'cache',
      hyperlinks: 'ignore',
      styles: 'ignore',
      entries: 'ignore',
      ...options,
    };

    this.styles = new StyleManager();
    this.styles.init();
    this._hasStyles = false;
    if (this.options.ownStyles !== undefined) this.ownStyles = !!this.options.ownStyles;
    this._damage = new Damage();
    // for the shared formulas, see row-reader.js
    this._moved = {count: 0};
    this._seen = new Set();
    // [name, kind] of the workbook and the sheets that were read, by what was known then
    this._taken = [];
    this._names = new StreamNames();
    // the names in the file of the parts that damage.js knows by the usual ones
    this._originals = new Map();
    this._damage.original = name => this._originals.get(name) || name;
  }

  // What was not whole in the file, and what of it is not in a stream, in the form of `Workbook.warnings`. All
  // of it is there at the end
  get warnings() {
    const {Warnings} = require('../../xlsx/keep/warnings');
    const warnings = new Warnings();
    if (this._isDone) this._addLeftOut();
    const names = new Map(this._sheets().map(({path: name, sheet}) => [name, sheet.name]));
    this._damage.warn(warnings, name => names.get(keyOf(name)));
    return warnings.list;
  }

  // [{path, sheet}] of the sheets that the workbook has
  _sheets() {
    const sheets = (this.model && this.model.sheets) || [];
    const rels = new Map((this.workbookRels || []).map(rel => [rel.Id, rel]));
    return sheets.map(sheet => {
      const rel = rels.get(sheet.rId) || {};
      return {path: this._names.pathOf(rel), type: rel.Type, sheet};
    });
  }

  // The sheet of the workbook that has this part, see `keyOf`. A file may have hundreds of them, so the list
  // is made again only if more of the file came
  _sheetOf(name) {
    const {book} = this._names;
    const {model, workbookRels, _found: found} = this;
    if (!found || found.model !== model || found.workbookRels !== workbookRels || found.book !== book) {
      const sheets = new Map(this._sheets().map(({path: part, sheet}) => [part, sheet]).reverse());
      this._found = {model, workbookRels, book, sheets};
    }
    return this._found.sheets.get(name);
  }

  // at the end of the file: what should be in it
  _checkParts() {
    const {options, _damage: damage, _seen: seen} = this;
    if (!seen.has('book')) damage.add(BOOK, 'is missing');
    if (!seen.has('bookRels')) damage.add(BOOK_RELS, 'is missing');
    this._sheets().forEach(({path: name, type, sheet}) => {
      if (name && (seen.has(name) || type !== RelType.Worksheet)) return;
      const why = name ? `${name} is missing` : `${BOOK_RELS} has nothing about it`;
      damage.others.push({worksheet: sheet.name, message: `The sheet is not in the workbook, because ${why}`});
    });
    this._isDone = true;
    if (options.styles === 'cache' && !this._hasStyles) this.styles = damage.withoutStyles();
  }

  // What is not in a stream takes time to find, so it waits until somebody asks for the warnings
  _addLeftOut() {
    const {_damage: damage, _names: names, _seen: seen} = this;
    this._isDone = false;
    this._checkTaken();
    const {leftOut} = require('./left-out');
    leftOut(seen, names.types).forEach(([key, count]) => damage.lost.push([key, undefined, count]));
    if (names.hasRibbon) damage.lost.push(['ribbon.stream', undefined, 1]);
  }

  // A part with a usual name counts before the rels come, and a sheet with one always, as in ExcelJS. If
  // the file says something else, the rows of this reader may not be those of the workbook
  _checkTaken() {
    const {_damage: damage, _names: names, _seen: seen} = this;
    if (!seen.has('book') || !seen.has('bookRels')) return;
    const known = new Set(this._sheets().map(({path: name}) => name));
    this._taken.forEach(([name, kind]) => {
      if (kind === 'book' && names.kindOf(name) !== 'book') {
        damage.others.push({message: `${name} was read as the workbook, but the file says that another part is it`});
      } else if (kind === 'sheet' && this.options.worksheets === 'emit' && !known.has(keyOf(name))) {
        damage.others.push({message: `${name} is read as a sheet, but the workbook has no such sheet`});
      }
    });
  }

  // The content of a small part, after a look at it. `name` is the usual one
  async _contentOf(entry, name = entry.path) {
    const content = await entry.content();
    if (name !== entry.path) this._originals.set(name, entry.path);
    this._damage.look(name, content.toString());
    return content;
  }

  async _parsePart(entry, name, xform) {
    const content = await this._contentOf(entry, name);
    if (name === BOOK && content.slice(0, BINARY.length).equals(BINARY)) {
      throw new Error('WorkbookReader (streaming) does not read an .xlsb. workbook.xlsx.read and readFile do');
    }
    try {
      return await xform.parseStream([content]);
    } catch (error) {
      throw this._damage.nameOf(name, error);
    }
  }

  // If all that a sheet needs is here. If not, it waits for the end of the file
  get _isReady() {
    const {sharedStrings, workbookRels, model, options} = this;
    return !!(sharedStrings && workbookRels && model) && (options.styles !== 'cache' || this._hasStyles);
  }

  _getStream(input) {
    if (isReadable(input)) {
      return input;
    }
    if (typeof input === 'string') {
      return fs.createReadStream(input);
    }
    throw new Error(`Could not recognise input: ${input}`);
  }

  async read(input, options) {
    try {
      for await (const {eventType, value} of this.parse(input, options)) {
        switch (eventType) {
          case 'shared-strings':
            this.emit(eventType, value);
            break;
          case 'worksheet':
            this.emit(eventType, value);
            await value.read();
            break;
          case 'hyperlinks':
            this.emit(eventType, value);
            break;
        }
      }
      this.emit('end');
      this.emit('finished');
    } catch (error) {
      this.emit('error', error);
    }
  }

  async *[Symbol.asyncIterator]() {
    for await (const {eventType, value} of this.parse()) {
      if (eventType === 'worksheet') {
        yield value;
      }
    }
  }

  async *parse(input, options) {
    if (options) this.options = options;
    const source = input || this.input;
    const stream = (this.stream = this._getStream(source));
    const zip = new ZipInput(stream, typeof source === 'string' ? path.resolve(source) : undefined);

    // worksheets, deferred for parsing after shared strings reading
    const waitingWorkSheets = [];
    // and the parts whose kind only the rels say, that come later
    const waiting = [];
    const {_names: names} = this;

    try {
      for await (const entry of zip.entries()) {
        const kind = names.kindOf(entry.path);
        if (entry.path === 'mimetype' && `${await entry.content()}`.includes('opendocument')) {
          throw new Error('WorkbookReader (streaming) does not read an .ods. workbook.xlsx.read and readFile do');
        }
        if (!kind) waiting.push(await zip.later(entry));
        else if (kind !== 'sheet') yield* this._parseSmall(entry, kind);
        else if (this._isReady) yield* this._parseWorksheet(entry);
        // nobody gets the ones that are not for `emit`
        else if (this.options.worksheets === 'emit') waitingWorkSheets.push(await zip.later(entry));
        else waitingWorkSheets.push({path: entry.path, isIgnored: true, close() {}});
        this._see(entry, kind);
      }
      // now it is known what these are, but the first ones say it of the others
      for (const kind of ['bookRels', 'book', 'strings', 'styles', 'sheetRels', 'sheet']) {
        for (const entry of waiting.filter(({path: name}) => names.kindOf(name) === kind)) {
          if (kind === 'sheet') waitingWorkSheets.push(entry);
          else yield* this._parseSmall(entry, kind);
          this._see(entry, kind);
        }
      }
      zip.close();
      this._checkParts();

      while (waitingWorkSheets.length) {
        yield* this._parseWorksheet(waitingWorkSheets.shift());
      }
    } finally {
      zip.close();
      await Promise.all([...waitingWorkSheets, ...waiting].map(entry => entry.close()));
    }
  }

  _see(entry, kind) {
    this._seen.add(keyOf(entry.path));
    if (kind) this._seen.add(kind);
    if (kind === 'book' || kind === 'sheet') this._taken.push([entry.path, kind]);
  }

  // a part that is not a sheet
  async *_parseSmall(entry, kind) {
    const {_names: names} = this;
    switch (kind) {
      case 'types':
        names.readTypes(await entry.textOrNothing());
        break;
      case 'root':
        names.readRoot(await entry.textOrNothing());
        break;
      case 'bookRels':
        await this._parseRels(entry);
        names.readBook(this.workbookRels, entry.path);
        break;
      case 'book':
        await this._parseWorkbook(entry);
        break;
      case 'strings':
        yield* this._parseSharedStrings(entry);
        break;
      case 'styles':
        await this._parseStyles(entry);
        break;
      case 'sheetRels':
        yield* this._parseHyperlinks([await this._contentOf(entry)], names.numberOf(entry.path.replace(/_rels[/\\]([^/\\]*)\.rels$/i, '$1')));
        break;
      default:
        break;
    }
  }

  _emitEntry(payload) {
    if (this.options.entries === 'emit') {
      this.emit('entry', payload);
    }
  }

  async _parseRels(entry) {
    this.workbookRels = await this._parsePart(entry, BOOK_RELS, new RelationshipsXform());
  }

  async _parseWorkbook(entry) {
    this._emitEntry({type: 'workbook'});

    const workbook = new WorkbookXform();
    await this._parsePart(entry, BOOK, workbook);
    if (this._damage.has(BOOK)) throw this._damage.errorOf(BOOK);

    this.properties = workbook.map.workbookPr;
    this.model = workbook.model;
  }

  async *_parseSharedStrings(entry) {
    this._emitEntry({type: 'shared-strings'});
    switch (this.options.sharedStrings) {
      case 'cache':
        this.sharedStrings = [];
        break;
      case 'emit':
        break;
      default:
        return;
    }

    if (entry.path !== STRINGS) this._originals.set(STRINGS, entry.path);
    let index = 0;
    const reader = engine ? engine.open(false, entry.isStored) : new TextReader(entry.isStored);
    const lists = readStrings(entry.blocks(reader), problem => this._damage.add(STRINGS, problem));
    // one list that grows text by text is copied each time that it is full
    let cached = [];
    const join = () => (cached.length > 1 ? [].concat(...cached) : cached[0]);
    try {
      for await (const strings of lists) {
        if (this.options.sharedStrings === 'cache') {
          cached.push(strings);
          // a function takes no more than some 100,000 arguments
          if (cached.length === 4096) cached = [join()];
        } else {
          for (const text of strings) yield {index: index++, text};
        }
      }
    } catch (error) {
      throw this._damage.nameOf(STRINGS, error);
    }
    if (cached.length) this.sharedStrings = join();
  }

  async _parseStyles(entry) {
    this._emitEntry({type: 'styles'});
    if (this.options.styles === 'cache') {
      this.styles = new StyleManager();
      await this._parsePart(entry, STYLES, this.styles);
      if (this._damage.has(STYLES)) this.styles = this._damage.withoutStyles();
      this.styles = StyleManager.orEmpty(this.styles);
      this._hasStyles = true;
      this.defaultFont = this.styles.fileStyles().font;
    }
  }

  // see engine/types.js for what the iterator gives
  *_parseWorksheet(entry) {
    const sheetNo = this._names.numberOf(entry.path);
    this._emitEntry({type: 'worksheet', id: sheetNo});
    const isWanted = !entry.isIgnored;
    const reader = isWanted && (engine ? engine.open(true, entry.isStored) : new TextReader(entry.isStored));
    const worksheetReader = new WorksheetReader({
      workbook: this,
      id: sheetNo,
      part: isWanted ? entry.path : undefined,
      iterator: isWanted ? entry.blocks(reader) : [],
      options: this.options,
    });

    const name = keyOf(entry.path);
    const sheet = this._sheetOf(name);
    if (sheet) {
      worksheetReader.id = sheet.id;
      worksheetReader.name = sheet.name;
      worksheetReader.state = sheet.state;
    }
    if (this.options.worksheets === 'emit') {
      yield {eventType: 'worksheet', value: worksheetReader};
    }
  }

  *_parseHyperlinks(iterator, sheetNo) {
    this._emitEntry({type: 'hyperlinks', id: sheetNo});
    const hyperlinksReader = new HyperlinkReader({
      workbook: this,
      id: sheetNo,
      iterator,
      options: this.options,
    });
    if (this.options.hyperlinks === 'emit') {
      yield {eventType: 'hyperlinks', value: hyperlinksReader};
    }
  }
}

// for reference - these are the valid values for options
WorkbookReader.Options = {
  worksheets: ['emit', 'ignore'],
  sharedStrings: ['cache', 'emit', 'ignore'],
  hyperlinks: ['cache', 'emit', 'ignore'],
  styles: ['cache', 'ignore'],
  entries: ['emit', 'ignore'],
};

module.exports = WorkbookReader;
