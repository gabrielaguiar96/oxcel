const fs = require('fs');
const path = require('path');
const {EventEmitter} = require('events');
const {Readable} = require('readable-stream');
const nodeStream = require('stream');
const {engine} = require('../../engine');
const {TextReader} = require('../../engine/js-stream');
const ZipInput = require('../zip-input');

const StyleManager = require('../../xlsx/xform/style/styles-xform');
const WorkbookXform = require('../../xlsx/xform/book/workbook-xform');
const RelationshipsXform = require('../../xlsx/xform/core/relationships-xform');

const {Damage, BOOK, BOOK_RELS, STRINGS, STYLES} = require('../../xlsx/damage');
const RelType = require('../../xlsx/rel-type');

const WorksheetReader = require('./worksheet-reader');
const HyperlinkReader = require('./hyperlink-reader');
const readStrings = require('./string-reader');

// the path in the zip of the target of a relation of xl/workbook.xml
const pathOf = target => path.posix.resolve('/xl', target).slice(1);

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
    this._damage = new Damage();
    this._seen = new Set();
  }

  // What was not whole in the file, in the form of `Workbook.warnings`. All of it is there at the end
  get warnings() {
    const warnings = {list: []};
    const names = new Map(this._sheets().map(({path: name, sheet}) => [name, sheet.name]));
    this._damage.warn(warnings, name => names.get(name));
    return warnings.list;
  }

  // [{path, sheet}] of the sheets that the workbook has
  _sheets() {
    const sheets = (this.model && this.model.sheets) || [];
    const rels = new Map((this.workbookRels || []).map(rel => [rel.Id, rel]));
    return sheets.map(sheet => {
      const {Target, Type} = rels.get(sheet.rId) || {};
      return {path: Target && pathOf(Target), type: Type, sheet};
    });
  }

  // at the end of the file: what should be in it
  _checkParts() {
    const {options, _damage: damage, _seen: seen} = this;
    [BOOK, BOOK_RELS].filter(name => !seen.has(name)).forEach(name => damage.add(name, 'is missing'));
    this._sheets().forEach(({path: name, type, sheet}) => {
      if (name && (seen.has(name) || type !== RelType.Worksheet)) return;
      const why = name ? `${name} is missing` : `${BOOK_RELS} has nothing about it`;
      damage.others.push({worksheet: sheet.name, message: `The sheet is not in the workbook, because ${why}`});
    });
    if (options.styles === 'cache' && !this._hasStyles) this.styles = damage.withoutStyles();
  }

  // the content of a small part, after a look at it
  async _contentOf(entry) {
    const content = await entry.content();
    this._damage.look(entry.path, content.toString());
    return content;
  }

  async _parsePart(entry, xform) {
    const content = await this._contentOf(entry);
    try {
      return await xform.parseStream([content]);
    } catch (error) {
      throw this._damage.nameOf(entry.path, error);
    }
  }

  // If all that a sheet needs is here. If not, it waits for the end of the file
  get _isReady() {
    const {sharedStrings, workbookRels, model, options} = this;
    return !!(sharedStrings && workbookRels && model) && (options.styles !== 'cache' || this._hasStyles);
  }

  _getStream(input) {
    if (input instanceof nodeStream.Readable || input instanceof Readable) {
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

    try {
      for await (const entry of zip.entries()) {
        let match;
        let sheetNo;
        this._seen.add(entry.path);
        switch (entry.path) {
          case '_rels/.rels':
            break;
          case 'xl/_rels/workbook.xml.rels':
            await this._parseRels(entry);
            break;
          case 'xl/workbook.xml':
            await this._parseWorkbook(entry);
            break;
          case 'xl/sharedStrings.xml':
            yield* this._parseSharedStrings(entry);
            break;
          case 'xl/styles.xml':
            await this._parseStyles(entry);
            break;
          default:
            if (entry.path.match(/xl\/worksheets\/sheet\d+[.]xml/)) {
              match = entry.path.match(/xl\/worksheets\/sheet(\d+)[.]xml/);
              sheetNo = match[1];
              if (this._isReady) {
                yield* this._parseWorksheet(entry, sheetNo);
              } else {
                // nobody gets the ones that are not for `emit`
                const isWanted = this.options.worksheets === 'emit';
                waitingWorkSheets.push({sheetNo, entry: isWanted ? await zip.later(entry) : null});
              }
            } else if (entry.path.match(/xl\/worksheets\/_rels\/sheet\d+[.]xml.rels/)) {
              match = entry.path.match(/xl\/worksheets\/_rels\/sheet(\d+)[.]xml.rels/);
              sheetNo = match[1];
              yield* this._parseHyperlinks([await this._contentOf(entry)], sheetNo);
            }
            break;
        }
      }
      zip.close();
      this._checkParts();

      while (waitingWorkSheets.length) {
        const {sheetNo, entry} = waitingWorkSheets.shift();
        yield* this._parseWorksheet(entry, sheetNo);
      }
    } finally {
      zip.close();
      await Promise.all(waitingWorkSheets.map(({entry}) => entry && entry.close()));
    }
  }

  _emitEntry(payload) {
    if (this.options.entries === 'emit') {
      this.emit('entry', payload);
    }
  }

  async _parseRels(entry) {
    this.workbookRels = await this._parsePart(entry, new RelationshipsXform());
  }

  async _parseWorkbook(entry) {
    this._emitEntry({type: 'workbook'});

    const workbook = new WorkbookXform();
    await this._parsePart(entry, workbook);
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

    let index = 0;
    const reader = engine ? engine.open(false, entry.isStored) : new TextReader(entry.isStored);
    const lists = readStrings(entry.blocks(reader), problem => this._damage.add(STRINGS, problem));
    try {
      for await (const strings of lists) {
        for (const text of strings) {
          if (this.options.sharedStrings === 'cache') this.sharedStrings.push(text);
          else yield {index: index++, text};
        }
      }
    } catch (error) {
      throw this._damage.nameOf(STRINGS, error);
    }
  }

  async _parseStyles(entry) {
    this._emitEntry({type: 'styles'});
    if (this.options.styles === 'cache') {
      this.styles = new StyleManager();
      await this._parsePart(entry, this.styles);
      if (this._damage.has(STYLES)) this.styles = this._damage.withoutStyles();
      this.styles = StyleManager.orEmpty(this.styles);
      this._hasStyles = true;
      this.defaultFont = this.styles.fileStyles().font;
    }
  }

  // see engine/types.js for what the iterator gives. `entry` is null if nobody will use it
  *_parseWorksheet(entry, sheetNo) {
    this._emitEntry({type: 'worksheet', id: sheetNo});
    const reader = entry && (engine ? engine.open(true, entry.isStored) : new TextReader(entry.isStored));
    const worksheetReader = new WorksheetReader({
      workbook: this,
      id: sheetNo,
      part: entry ? `xl/worksheets/sheet${sheetNo}.xml` : undefined,
      iterator: entry ? entry.blocks(reader) : [],
      options: this.options,
    });

    const name = `xl/worksheets/sheet${sheetNo}.xml`;
    const matchingRel = (this.workbookRels || []).find(rel => rel.Target && pathOf(rel.Target) === name);
    const sheets = (this.model && this.model.sheets) || [];
    const matchingSheet = matchingRel && sheets.find(sheet => sheet.rId === matchingRel.Id);
    if (matchingSheet) {
      worksheetReader.id = matchingSheet.id;
      worksheetReader.name = matchingSheet.name;
      worksheetReader.state = matchingSheet.state;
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
