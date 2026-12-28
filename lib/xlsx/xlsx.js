const fs = require('fs');

const utils = require('../utils/utils');
const toBytes = require('../utils/to-bytes');

const engines = require('../engine');
const {checkSizes, checkKept, isLimit} = require('../engine/limits');
const {Refusal} = require('../engine/types');
const lazy = require('../utils/lazy')({
  ZipReader: () => require('../utils/zip-reader'),
  Stream: () => require('stream'),
  ZipStream: () => require('../utils/zip-stream'),
  StreamBuf: () => require('../utils/stream-buf'),
  CutZip: () => require('../utils/cut-zip'),
  XmlStream: () => require('../utils/xml-stream'),
  BrowserBufferDecode: () => require('../utils/browser-buffer-decode'),
  StylesXform: () => require('./xform/style/styles-xform'),
  CoreXform: () => require('./xform/core/core-xform'),
  SharedStringsXform: () => require('./xform/strings/shared-strings-xform'),
  RelationshipsXform: () => require('./xform/core/relationships-xform'),
  ContentTypesXform: () => require('./xform/core/content-types-xform'),
  AppXform: () => require('./xform/core/app-xform'),
  WorkbookXform: () => require('./xform/book/workbook-xform'),
  WorksheetXform: () => require('./xform/sheet/worksheet-xform'),
  DrawingXform: () => require('./xform/drawing/drawing-xform'),
  TableXform: () => require('./xform/table/table-xform'),
  PivotCacheRecordsXform: () => require('./xform/pivot-table/pivot-cache-records-xform'),
  PivotCacheDefinitionXform: () => require('./xform/pivot-table/pivot-cache-definition-xform'),
  PivotTableXform: () => require('./xform/pivot-table/pivot-table-xform'),
  CommentsXform: () => require('./xform/comment/comments-xform'),
  VmlNotesXform: () => require('./xform/comment/vml-notes-xform'),
  Xml: () => require('./keep/xml'),
  theme1Xml: () => require('./xml/theme1'),
  Warnings: () => require('./keep/warnings'),
  Damage: () => require('./damage'),
  Incomplete: () => require('./incomplete'),
  FastWrite: () => require('./fast-write'),
  FastRead: () => require('./fast-read'),
  Zip: () => require('../engine/zip'),
  TableNames: () => require('../doc/table-names'),
  SpliceTables: () => require('../doc/splice-tables'),
  Xls: () => require('../xls'),
  Hyperlinks: () => require('./hyperlinks'),
  PreserveRead: () => require('./preserve-read'),
  Targets: () => require('./targets'),
  Metadata: () => require('./metadata'),
  DynamicArrays: () => require('./dynamic-arrays'),
  PreserveWrite: () => require('./preserve-write'),
  FormerNames: () => require('../doc/former-names'),
  CellPictures: () => require('./cell-pictures'),
  PartNames: () => require('./part-names'),
  ReadSheet: () => require('./keep/read-sheet'),
  FastSax: () => require('../utils/fast-sax'),
  Encoding: () => require('./encoding'),
  Strict: () => require('./strict'),
  Notes: () => require('./keep/notes'),
  Parts: () => require('./chart/parts'),
  CellValues: () => require('./chart/cell-values'),
  Pivots: () => require('./keep/pivots'),
  Cells: () => require('./keep/cells'),
});

// Metadata.PART
const METADATA = 'xl/metadata.xml';
// first for the model, and then for what the model does not have
const READ_TWICE = new RegExp(
  '^(?:docProps/(?:app|core)|xl/(?:workbook|styles|comments[^/]*|tables/[^/]+|worksheets/[^/]+))[.]xml$'
);
// of these, the ones that can be long. See _feed
const FED = /^xl\/(?:styles|worksheets\/sheet\d+)[.]xml$/;

function fsReadFileAsync(filename, options) {
  return new Promise((resolve, reject) => {
    fs.readFile(filename, options, (error, data) => {
      if (error) {
        reject(error);
      } else {
        resolve(data);
      }
    });
  });
}

// the options of `load` for an engine
// `filled` is of lib/isolated: the limits for the cells with a value
const readLimits = ({maxRows, maxCols, ignoreNodes, filled}) => {
  if (ignoreNodes && ignoreNodes.includes('sheetData')) return {};
  [maxRows, maxCols].forEach(limit => {
    if (limit && !(Number.isInteger(limit) && limit > 0 && limit < 2 ** 32)) throw new Refusal('unusual limit');
  });
  return {maxRows, maxCols, filled};
};

// The bytes of an entry of ZipReader, which does not look at the crc
const bytesOf = async (entry, name, damage) => {
  const bytes = await entry.async('nodebuffer');
  // see _addMedium
  if (name.includes('xl/media/')) return bytes;
  const {crc32} = entry._data || {};
  // a browser would need too long. ZipReader has a sign in the crc
  // eslint-disable-next-line no-bitwise
  if (!process.browser && crc32 && lazy.Zip.isChanged(bytes, crc32 >>> 0)) damage.changed.add(name);
  return bytes;
};

// no .xls starts with these. An ArrayBuffer has no bytes to look at here, and is asked about like any other data
const isZip = data => !!data && data[0] === 0x50 && data[1] === 0x4b;

// The files of a zip with the names of part-names.js
const renameFiles = (files, {names, contents}) =>
  files
    .filter(({dir}) => !dir)
    .map(file => {
      const old = lazy.PartNames.withoutSlash(file.name);
      const name = names.get(old) || old;
      const content = contents.get(name);
      const changes = {name: {value: name}};
      if (content) {
        changes._data = {value: undefined};
        changes.async = {value: async type => (type === 'string' ? content.toString() : content)};
      }
      return Object.create(file, changes);
    });

// if a part that an engine has unpacked says that it is not UTF-8
const NOT_UTF8 = /^<\?xml\s[^>]*?\bencoding\s*=\s*["'](?!utf-?8["'])/i;
// <?xml version="1.0" encoding="UTF-8", as almost all writers have it. A file may have hundreds of small parts
const isUtf8 = data => data[30] === 85 && data[31] === 84 && data[32] === 70 && data[33] === 45 && data[34] === 56;
const hasEncoding = ({name, head, data}) => {
  if (head !== undefined) return NOT_UTF8.test(head);
  return !!data && !!data.length && !isUtf8(data) && lazy.Strict.isXml(name) && !!lazy.Encoding.encodingOf(data);
};

// ids for the rels that oxcel writes, where others have one already
const idsAfter = rels => {
  const taken = new Set(rels.map(({Id}) => Id));
  let count = 0;
  return () => {
    do count++;
    while (taken.has(`rId${count}`));
    return `rId${count}`;
  };
};

// what CellPictures gives for a workbook without any
const NO_CELL_PICTURES = {lost: 0, add() {}, addTo() {}, addToKept() {}};

const DRAWING = /^xl\/drawings\/[a-zA-Z0-9]+\.xml$/;
const isDrawingPart = name => name.startsWith('xl/drawings/') && DRAWING.test(name);

// The model of a table with what only the file needs. The other fields come later, and to add them then takes
// longer. So does a copy with `...`, for a table of a file has properties that are not enumerable.
// A field that is not in this list does not get to the file
const toFileTable = (table, target, keep) => ({
  name: table.name,
  displayName: table.displayName,
  tableRef: table.tableRef,
  headerRow: table.headerRow,
  totalsRow: table.totalsRow,
  columns: table.columns,
  autoFilterRef: table.autoFilterRef,
  style: table.style,
  preserved: table.preserved,
  target,
  keep,
  id: undefined,
  rId: undefined,
  fileNames: undefined,
  preservedRels: undefined,
});

const isOfSheets = ({Type}) => lazy.Damage.OF_SHEETS.includes(Type);

class XLSX {
  constructor(workbook) {
    this.workbook = workbook;
  }

  // ===============================================================================
  // Workbook
  // =========================================================================
  // Read

  async readFile(filename, options) {
    if (!(await utils.fs.exists(filename))) {
      throw new Error(`File not found: ${filename}`);
    }
    const stream = fs.createReadStream(filename);
    try {
      const workbook = await this.read(stream, options);
      stream.close();
      return workbook;
    } catch (error) {
      stream.close();
      throw error;
    }
  }

  // Without those that go nowhere
  async parseRels(stream) {
    const xform = new lazy.RelationshipsXform();
    const rels = await xform.parseStream(stream);
    if (!Array.isArray(rels)) return undefined;
    return rels
      .filter(({Id, Target}) => Id !== undefined && Target !== undefined)
      .map(rel => (rel.Type === undefined ? {...rel, Type: ''} : rel));
  }

  parseWorkbook(stream, xform = new lazy.WorkbookXform()) {
    return xform.parseStream(stream);
  }

  parseSharedStrings(stream) {
    const xform = new lazy.SharedStringsXform();
    return xform.parseStream(stream);
  }

  reconcile(model, options, damage = new lazy.Damage.Damage()) {
    // a piece that has something strange in it is left out
    const tryPiece = (name, action) => {
      try {
        action();
        return true;
      } catch (error) {
        damage.fail(typeof name === 'function' ? name() : name, error);
        return false;
      }
    };
    const workbookXform = new lazy.WorkbookXform();
    // without the numbers of this list, a cell would have other data
    if (!model.fast) model.sharedStrings = new lazy.Damage.CheckedStrings(model.sharedStrings, damage);
    const worksheetXform = model.fast
      ? new lazy.FastRead.FastReadWorksheetXform(options)
      : new lazy.WorksheetXform(options);

    workbookXform.reconcile(model);

    if (!model.styles || damage.has(lazy.Damage.STYLES)) model.styles = damage.withoutStyles();

    // reconcile drawings with their rels
    const drawingOptions = {
      media: model.media,
      mediaIndex: model.mediaIndex,
    };
    Object.keys(model.drawings).forEach(name => {
      const drawing = model.drawings[name];
      const drawingRel = model.drawingRels[name];
      if (drawingRel) {
        drawingOptions.rels = drawingRel.reduce((o, rel) => {
          o[rel.Id] = rel;
          return o;
        }, {});
        (drawing.anchors || []).forEach(anchor => {
          const hyperlinks = anchor.picture && anchor.picture.hyperlinks;
          if (hyperlinks && drawingOptions.rels[hyperlinks.rId]) {
            hyperlinks.hyperlink = drawingOptions.rels[hyperlinks.rId].Target;
            delete hyperlinks.rId;
          }
        });
        const isGood = tryPiece(`xl/drawings/${name}.xml`, () =>
          new lazy.DrawingXform().reconcile(drawing, drawingOptions)
        );
        if (!isGood) delete model.drawings[name];
      }
    });

    // reconcile tables with the default styles
    const tableOptions = {
      styles: model.styles,
    };
    const targets = Object.keys(model.tables);
    const tableXform = targets.length ? new lazy.TableXform() : undefined;
    targets.forEach(target => {
      const nameOf = () => lazy.Targets.resolveTarget('xl/worksheets/sheet1.xml', target) || target;
      const isGood = tryPiece(nameOf, () => tableXform.reconcile(model.tables[target], tableOptions));
      if (!isGood) delete model.tables[target];
    });

    const sheetOptions = {
      styles: model.styles,
      dynamicArrays: model.dynamicArrays,
      sharedStrings: model.sharedStrings,
      media: model.media,
      mediaIndex: model.mediaIndex,
      date1904: model.properties && model.properties.date1904,
      drawings: model.drawings,
      comments: model.comments,
      tables: model.tables,
      vmlDrawings: model.vmlDrawings,
    };
    model.worksheets.forEach(worksheet => {
      worksheet.relationships = model.worksheetRels[worksheet.sheetNo];
      // no function here: V8 can keep one that an object gets later, and all that it knows, for long
      sheetOptions.damage = damage;
      sheetOptions.sheetName = worksheet.name;
      try {
        worksheetXform.reconcile(worksheet, sheetOptions);
      } catch (error) {
        if (isLimit(error) || error instanceof Refusal || error.part) throw error;
        throw damage.newError(`xl/worksheets/sheet${worksheet.sheetNo}.xml`, 'cannot be read', error);
      }
    });

    // delete unnecessary parts
    delete model.worksheetHash;
    delete model.worksheetRels;
    delete model.globalRels;
    delete model.sharedStrings;
    delete model.workbookRels;
    delete model.sheetDefs;
    model.fileStyles = model.styles.fileStyles();
    model.defaultFont = model.fileStyles.font;
    delete model.styles;
    delete model.mediaIndex;
    delete model.drawings;
    delete model.drawingRels;
    delete model.vmlDrawings;
    delete model.fast;
    delete model.validationBudget;
    delete model.tableXform;
  }

  async _processWorksheetEntry(stream, model, sheetNo, options, path, packed, damage) {
    const {validationBudget} = model;
    const {cells} = validationBudget;
    const makeXform = () => {
      validationBudget.cells = cells;
      return model.fast
        ? new lazy.FastRead.FastReadWorksheetXform({...options, validationBudget})
        : new lazy.WorksheetXform({...options, validationBudget});
    };
    const worksheet = await this._feed(stream, path, damage, makeXform);
    if (packed) worksheet.packed = packed;
    worksheet.sheetNo = sheetNo;
    model.worksheetHash[path] = worksheet;
    model.worksheets.push(worksheet);
  }

  async _processCommentEntry(stream, model, name) {
    const xform = new lazy.CommentsXform();
    const comments = await xform.parseStream(stream);
    if (comments) model.comments[`../${name}.xml`] = comments;
  }

  async _processTableEntry(stream, model, name) {
    // one for all of them, but for the ones after an error
    const xform = model.tableXform || new lazy.TableXform();
    model.tableXform = undefined;
    xform.model = undefined;
    const table = await xform.parseStream(stream);
    model.tableXform = xform;
    if (table) model.tables[`../tables/${name}.xml`] = table;
  }

  async _processWorksheetRelsEntry(stream, model, sheetNo) {
    model.worksheetRels[sheetNo] = await this.parseRels(stream);
  }

  async _processMediaEntry(entry, model, filename) {
    await new Promise((resolve, reject) => {
      const streamBuf = new lazy.StreamBuf();
      streamBuf.on('finish', () => {
        this._addMedium(filename, streamBuf.toBuffer(), model, entry.known);
        resolve();
      });
      entry.on('error', error => {
        reject(error);
      });
      entry.pipe(streamBuf);
    });
  }

  async _processDrawingEntry(entry, model, name) {
    const xform = new lazy.DrawingXform();
    const drawing = await xform.parseStream(entry);
    if (drawing) model.drawings[name] = drawing;
  }

  async _processDrawingRelsEntry(entry, model, name) {
    model.drawingRels[name] = await this.parseRels(entry);
  }

  // Rules, validations and links can be many: the xform reads them at once, without a list of all. `make` gives one,
  // and another if the fast parser cannot read this. Gives what the xform finds
  async _feed(stream, name, damage, make) {
    // not of an engine
    if (!Array.isArray(stream)) return make().parseStream(stream);
    const [text] = stream;
    let isFast = true;
    stream.isLooked = true;
    const renew = () => {
      isFast = false;
      damage.look(name, text);
      return make();
    };
    const result = await make().parseStream(stream, renew);
    if (isFast) damage.lookAtRoot(name, stream.indexes.get(text).names[0]);
    return result;
  }

  // A text that the xforms read first, and then the code that looks for what the models do not have
  _readTwice(stream, texts, name) {
    this._keepText(stream[0], texts, name);
    stream.indexes = lazy.Xml.indexes;
    return stream;
  }

  _keepText(text, texts, name) {
    // a file can have two parts with one name
    if (texts.has(name)) lazy.Xml.indexes.release(texts.get(name));
    texts.set(name, text);
    lazy.Xml.indexes.hold(text);
  }

  async _processVmlDrawingEntry(entry, model, name, texts) {
    let text = '';
    for await (const chunk of entry) text += chunk;
    text = lazy.Notes.closeTags(text);
    const stream = this._readTwice([text], texts, `xl/drawings/${name}.vml`);
    const renew = () => new lazy.VmlNotesXform();
    const vmlDrawing = await renew().parseStream(stream, renew);
    if (vmlDrawing) model.vmlDrawings[`../drawings/${name}.vml`] = vmlDrawing;
  }

  // The comments, shapes and tables whose files have other names than those of Excel. Only the rels of
  // the sheets know them. One that is missing is left out
  async _processOtherParts(model, names, getData, damage) {
    const kinds = new Map([
      [XLSX.RelType.Comments, [model.comments, () => new lazy.CommentsXform()]],
      [XLSX.RelType.VmlDrawing, [model.vmlDrawings, () => new lazy.VmlNotesXform()]],
      [XLSX.RelType.Table, [model.tables, () => new lazy.TableXform()]],
    ]);
    let files;
    for (const {sheetNo} of model.worksheets) {
      // a sheet may have many links, and they are not here
      const rels = (model.worksheetRels[sheetNo] || []).filter(isOfSheets);
      if (rels.length && !files) files = new Map(names.map(name => [name.toLowerCase(), name]));
      for (const {Type, Target, TargetMode} of rels) {
        const [parts, makeXform] = kinds.get(Type) || [];
        if (TargetMode !== 'External' && !(parts && parts[Target])) {
          const path = lazy.Targets.resolveTarget(`xl/worksheets/sheet${sheetNo}.xml`, Target) || Target;
          const name = files.get(path.toLowerCase());
          if (!name) damage.add(path, 'is missing');
          else if (parts && !damage.has(name)) {
            try {
              // eslint-disable-next-line no-await-in-loop
              const text = (await getData(name)).toString();
              damage.look(name, text);
              // eslint-disable-next-line no-await-in-loop
              const part = await makeXform().parseStream([text]);
              if (part) parts[Target] = part;
            } catch (error) {
              damage.fail(name, error);
            }
          }
        }
      }
    }
  }

  async _processThemeEntry(entry, model, name) {
    await new Promise((resolve, reject) => {
      // TODO: stream entry into buffer and store the xml in the model.themes[]
      const stream = new lazy.StreamBuf();
      entry.on('error', reject);
      stream.on('error', reject);
      stream.on('finish', () => {
        model.themes[name] = stream.read().toString();
        resolve();
      });
      entry.pipe(stream);
    });
  }

  /**
   * @deprecated since version 4.0. You should use `#read` instead. Please follow upgrade instruction: https://github.com/exceljs/exceljs/blob/master/UPGRADE-4.0.md
   */
  createInputStream() {
    throw new Error(
      '`XLSX#createInputStream` is deprecated. You should use `XLSX#read` instead. This method will be removed in version 5.0. Please follow upgrade instruction: https://github.com/exceljs/exceljs/blob/master/UPGRADE-4.0.md'
    );
  }

  async read(stream, options) {
    // TODO: Remove once node v8 is deprecated
    // Detect and upgrade old streams
    if (!stream[Symbol.asyncIterator] && stream.pipe) {
      stream = stream.pipe(new lazy.Stream.PassThrough());
    }
    const chunks = [];
    for await (const chunk of stream) {
      chunks.push(chunk);
    }
    return this.load(Buffer.concat(chunks), options);
  }

  async load(data, options) {
    let buffer;
    if (options && options.base64) {
      buffer = Buffer.from(data.toString(), 'base64');
    } else {
      buffer = data;
    }

    // an old .xls, whatever its name is
    if (!isZip(buffer) && lazy.Xls.isXls(buffer)) {
      return lazy.Xls.load(this.workbook, toBytes(buffer), readLimits(options || {}), options);
    }
    try {
      return await this._loadZip(buffer, options);
    } catch (error) {
      const mayLack = options && options.allowIncomplete === true && !process.browser && !isLimit(error);
      const bytes = mayLack && toBytes(buffer);
      if (!bytes) throw error;
      return lazy.Incomplete.load(this, bytes, options, error);
    }
  }

  async _loadZip(buffer, options) {
    const {engine, strict} = engines;
    let damage = new lazy.Damage.Damage(!!(options && options.checkParts));
    let refusal;
    // most files have them
    const usual = async (entries, getData, parsed, isEncoded) => {
      const {withoutSlash, usualNames} = lazy.PartNames;
      const byName = new Map(entries.filter(({dir}) => !dir).map(entry => [withoutSlash(entry.name), entry]));
      const plan = await usualNames([...byName.keys()], name => {
        const {data: bytes} = byName.get(name);
        return bytes && bytes.length ? bytes : getData(name);
      }, parsed, isEncoded);
      // these are the old names
      if (plan && parsed) parsed.clear();
      if (plan) {
        const {original} = damage;
        damage.original = original ? name => original(plan.original(name)) : plan.original;
        damage.changed = new Set([...damage.changed].map(name => plan.names.get(name) || name));
      }
      return plan;
    };
    if (engine) {
      let bytes = toBytes(buffer);
      if (bytes) {
        let entries;
        try {
          entries = await engine.read(bytes, readLimits(options || {}));
          entries.forEach(({name, isChanged}) => isChanged && damage.changed.add(name));
          const again = async plan => {
            if (!plan) return;
            bytes = lazy.FastRead.rename(bytes, plan);
            // the first ones need not be in memory now
            entries = undefined;
            entries = await engine.read(bytes, readLimits(options || {}));
          };
          await again(await usual(entries, lazy.FastRead.unpacker(bytes), damage.parsed));
          // not before, for an engine unpacks only what has a usual name
          if (entries.some(hasEncoding)) {
            await again(await usual(entries, lazy.FastRead.unpacker(bytes), damage.parsed, true));
          }
        } catch (error) {
          // the file has more rows or columns than the user wants, or it needs too much memory
          if (!(error instanceof Refusal)) throw error;
          refusal = error;
          entries = undefined;
        }
        if (entries) {
          try {
            return await this._loadEntries(entries, options, true, lazy.FastRead.unpacker(bytes), damage);
          } catch (error) {
            refusal = error;
          }
        }
      }
    }

    // the original way. If it fails too, its error is the one that people know
    lazy.CutZip.checkEnd(buffer);
    const zip = await lazy.ZipReader.load(buffer);
    if (engine) {
      const sizes = Object.values(zip.files).map(({_data: {uncompressedSize}}) => Math.max(uncompressedSize, 0));
      checkSizes(sizes, buffer.length || buffer.byteLength || 0);
    }
    // the original engine has no limit for a file, but what oxcel keeps in memory has one
    const keep = checkKept();
    let files = Object.values(zip.files);
    let byName;
    const setFiles = list => {
      files = list;
      byName = new Map(list.map(file => [lazy.PartNames.withoutSlash(file.name), file]));
    };
    setFiles(files);
    const getData = async name => {
      const entry = byName.get(name);
      if (!engine) keep(entry._data);
      return bytesOf(entry, name, damage);
    };
    damage = new lazy.Damage.Damage(!!(options && options.checkParts));
    // an engine refuses some of the parts that are not UTF-8, and then nobody knows which
    let isEncoded = false;
    for (const file of refusal ? files.filter(({name, dir}) => !dir && lazy.Strict.isXml(name)) : []) {
      // eslint-disable-next-line no-await-in-loop
      isEncoded = isEncoded || !!lazy.Encoding.encodingOf(await file.start());
    }
    const plan = await usual(files, getData, undefined, isEncoded);
    if (plan) setFiles(renameFiles(files, plan));
    const workbook = await this._loadEntries(files, options, false, getData, damage);
    // an engine may leave a damaged file to the original code
    if (refusal && strict && !damage.parts.size) throw refusal;
    return workbook;
  }

  // Pictures and themes that an engine has unpacked need no stream. False for all the others
  _takeBytes({data, sum}, entryName, model, damage) {
    if (!entryName.includes('xl/theme/') && !entryName.includes('xl/media/')) return false;
    const [, theme] = entryName.match(/xl\/theme\/([a-zA-Z0-9]+)[.]xml/) || [];
    const [, medium] = entryName.match(/xl\/media\/([^/]+)$/) || [];
    if (theme) {
      this._lookAtTheme(entryName, data, damage);
      model.themes[theme] = data ? data.toString() : '';
    } else if (medium) {
      this._addMedium(medium, data, model, sum && {sum, name: damage.original(entryName)});
    } else {
      return false;
    }
    return true;
  }

  // All of the text only with the option `checkParts`
  _lookAtTheme(name, data, damage) {
    if (!damage.lookAt(name, data) || !damage.isThorough) return;
    const {isUtf16, scan} = lazy.PreserveRead;
    if (!isUtf16(data) && !scan(data.toString(), () => {})) damage.add(name, 'cannot be read');
  }

  // `known` is {sum, name}: the crc that the file says for a picture, and its name there. To look at it takes long
  // for big ones, so that is only for a new file, where somebody calculates it anyway. See addMedia
  _addMedium(filename, data, model, known) {
    const lastDot = filename.lastIndexOf('.');
    // if we can't determine extension, ignore it
    if (lastDot < 1) return;
    const name = filename.substr(0, lastDot);
    model.mediaIndex[filename] = model.media.length;
    model.mediaIndex[name] = model.media.length;
    // an empty file is a picture too, so that the workbook can be written
    const buffer = data || Buffer.alloc(0);
    model.media.push({type: 'image', name, extension: filename.substr(lastDot + 1), buffer});
    if (known) {
      if (!model.mediaSums) model.mediaSums = new Map();
      model.mediaSums.set(buffer, known);
    }
  }

  // The text of a part for `parseStream`, with what the fast parser finds in it. See ../utils/fast-sax.js
  _parsePart(name, text, damage, found) {
    const stream = [text];
    // a drawing of notes is read later
    if (!lazy.Damage.isRead(name)) return stream;
    const isDrawing = name.endsWith('.vml');
    // see _feed
    if (FED.test(name)) return stream;
    if (!found && text && !isDrawing) {
      found = lazy.FastSax.read(text, READ_TWICE.test(name) ? lazy.Xml.indexes.closed : undefined);
    }
    if (found) damage.lookAtRoot(name, found.nodes[0].name);
    else damage.look(name, text);
    stream.found = found;
    return stream;
  }

  // The content of an entry as something to read with `for await`. The text of a sheet without its rows
  // goes to `outsides`
  async _entryStream(entry, entryName, fast, outsides, damage) {
    const raw =
      entry.head === undefined &&
      (entryName.includes('xl/media/') ||
        // themes are not parsed as stream
        (entryName.includes('xl/theme/') && /xl\/theme\/[a-zA-Z0-9]+[.]xml/.test(entryName)));
    if (raw) {
      const stream = new lazy.Stream.PassThrough();
      const data = fast ? entry.data : await bytesOf(entry, entryName, damage);
      if (entryName.startsWith('xl/theme/')) this._lookAtTheme(entryName, data, damage);
      const {crc32} = entry._data || {};
      // eslint-disable-next-line no-bitwise
      if (crc32) stream.known = {sum: crc32 >>> 0, name: damage.original(entryName)};
      stream.end(data);
      return stream;
    }
    const [, sheetNo] = entryName.match(/xl\/worksheets\/sheet(\d+)[.]xml/) || [];
    if (fast) {
      if (entry.head !== undefined) {
        const rows = entry.sheet ? '<sheetData/>' : '';
        const text = lazy.Xml.plainNames(`${entry.head}${rows}${entry.tail || ''}`);
        if (entry.sheet && entry.sheet.xml.some(lazy.Xml.hasCodes)) outsides.hasCodes = true;
        if (sheetNo) {
          const hasTags = !!entry.sheet && entry.sheet.attributes.length > 0;
          outsides[sheetNo] = {text, rows: hasTags ? lazy.Cells.readRows({sheet: entry.sheet}) : undefined};
          return this._parsePart(entryName, text, damage);
        }
        damage.look(entryName, text);
        return [text];
      }
      const rels = damage.parsed.get(entryName);
      damage.parsed.delete(entryName);
      let text = rels ? rels.text : (entry.data && entry.data.toString()) || '';
      if (isDrawingPart(entryName)) text = lazy.Xml.usualDrawing(text);
      if (entryName.startsWith('xl/comments') && lazy.Xml.hasCodes(text)) outsides.hasCodes = true;
      return this._parsePart(entryName, text, damage, rels);
    }

    // use object mode to avoid buffer-string convention
    const stream = new lazy.Stream.PassThrough({
      writableObjectMode: true,
      readableObjectMode: true,
    });
    let content;
    // https://www.npmjs.com/package/process
    if (process.browser) {
      // running in browser, use TextDecoder if possible
      content = lazy.BrowserBufferDecode.bufferToString(await bytesOf(entry, entryName, damage));
    } else {
      // running in node.js
      content = (await bytesOf(entry, entryName, damage)).toString();
    }
    if (lazy.Damage.isRead(entryName)) damage.look(entryName, content);
    if (sheetNo || entryName === lazy.Damage.STRINGS) content = lazy.Xml.plainNames(content);
    if (isDrawingPart(entryName)) content = lazy.Xml.usualDrawing(content);
    const hasTexts = sheetNo || entryName === lazy.Damage.STRINGS || entryName.startsWith('xl/comments');
    if (hasTexts && lazy.Xml.hasCodes(content)) outsides.hasCodes = true;
    if (entryName === lazy.Damage.STRINGS) outsides.hasPhonetics = content.includes('<rPh');
    if (sheetNo) {
      const start = content.search(/<sheetData[\s>]/);
      const end = content.lastIndexOf('</sheetData>');
      const hasRows = start >= 0 && end >= start;
      outsides[sheetNo] = {
        text: hasRows ? `${content.slice(0, start)}<sheetData/>${content.slice(end + 12)}` : content,
        rows: hasRows ? lazy.Cells.readRows({text: content}) : undefined,
      };
    }
    const chunkSize = 16 * 1024;
    for (let i = 0; i < content.length; i += chunkSize) {
      stream.write(content.substring(i, i + chunkSize));
    }
    stream.end();
    return stream;
  }

  // Puts a part of the file in the model
  async _processEntry(stream, model, entryName, {entry, options, fast, outsides, texts, damage}) {
    switch (entryName) {
      case '_rels/.rels':
        model.globalRels = await this.parseRels(stream);
        break;

      case 'xl/workbook.xml': {
        const xform = new lazy.WorkbookXform();
        const workbook = await this.parseWorkbook(stream, xform);
        model.sheets = workbook.sheets;
        model.definedNames = workbook.definedNames;
        model.workbookProtection = workbook.workbookProtection;
        model.views = workbook.views;
        model.properties = workbook.properties;
        model.codeName = xform.codeName;
        model.externalReferences = xform._found('externalReferences') || [];
        model.calcProperties = workbook.calcProperties;
        break;
      }

      case 'xl/_rels/workbook.xml.rels':
        model.workbookRels = await this.parseRels(stream);
        break;

      case 'xl/sharedStrings.xml':
        if (fast) {
          model.sharedStrings = new lazy.FastRead.ReadStrings(entry);
          if (model.sharedStrings.hasCodes) outsides.hasCodes = true;
          break;
        }
        model.sharedStrings = new lazy.SharedStringsXform();
        await model.sharedStrings.parseStream(stream);
        model.sharedStrings.hasPhonetics = outsides.hasPhonetics;
        break;

      case 'xl/styles.xml':
        await this._feed(stream, entryName, damage, () => {
          model.styles = new lazy.StylesXform();
          return model.styles;
        });
        break;

      case 'docProps/app.xml': {
        const appXform = new lazy.AppXform();
        const appProperties = (await appXform.parseStream(stream)) || {};
        model.company = appProperties.company;
        model.manager = appProperties.manager;
        break;
      }

      case 'docProps/core.xml': {
        const coreXform = new lazy.CoreXform();
        const coreProperties = await coreXform.parseStream(stream);
        Object.assign(model, coreProperties);
        break;
      }

      default: {
        let match;
        // there may be many
        if (entryName.startsWith('xl/tables/')) {
          match = entryName.match(/xl\/tables\/(table\d+)[.]xml/);
          if (match) await this._processTableEntry(stream, model, match[1]);
          break;
        }
        match = entryName.match(/xl\/worksheets\/sheet(\d+)[.]xml/);
        if (match) {
          await this._processWorksheetEntry(stream, model, match[1], options, entryName, entry.sheet, damage);
          break;
        }
        match = entryName.match(/xl\/worksheets\/_rels\/sheet(\d+)[.]xml.rels/);
        if (match) {
          await this._processWorksheetRelsEntry(stream, model, match[1]);
          break;
        }
        match = entryName.match(/xl\/theme\/([a-zA-Z0-9]+)[.]xml/);
        if (match) {
          await this._processThemeEntry(stream, model, match[1]);
          break;
        }
        match = entryName.match(/xl\/media\/([^/]+)$/);
        if (match) {
          await this._processMediaEntry(stream, model, match[1]);
          break;
        }
        match = entryName.match(/xl\/drawings\/([a-zA-Z0-9]+)[.]xml/);
        if (match) {
          await this._processDrawingEntry(stream, model, match[1]);
          break;
        }
        match = entryName.match(/xl\/(comments\d+)[.]xml/);
        if (match) {
          await this._processCommentEntry(stream, model, match[1]);
          break;
        }
        match = entryName.match(/xl\/tables\/(table\d+)[.]xml/);
        if (match) {
          await this._processTableEntry(stream, model, match[1]);
          break;
        }
        match = entryName.match(/xl\/drawings\/_rels\/([a-zA-Z0-9]+)[.]xml[.]rels/);
        if (match) {
          await this._processDrawingRelsEntry(stream, model, match[1]);
          break;
        }
        match = entryName.match(/xl\/drawings\/(vmlDrawing\d+)[.]vml/);
        if (match) {
          await this._processVmlDrawingEntry(stream, model, match[1], texts);
          break;
        }
      }
    }
  }

  // Throws if something is damaged and there is no data without it, and finds what is not there
  _checkParts(model, names, damage, outsides) {
    const all = new Set(names);
    const hasPart = name => all.has(name);
    if (damage.has(lazy.Damage.BOOK)) throw damage.errorOf(lazy.Damage.BOOK);
    // ExcelJS opens a file without these, and so does oxcel
    [lazy.Damage.BOOK, lazy.Damage.BOOK_RELS, lazy.Damage.RELS, lazy.Damage.TYPES].filter(name => !hasPart(name)).forEach(name => damage.add(name, 'is missing'));
    model.sheets = model.sheets || [];

    model.workbookRels = model.workbookRels || [];
    const relsById = new Map(model.workbookRels.map(rel => [rel.Id, rel]));
    const relOf = ({rId}) => relsById.get(rId);
    if (damage.has(lazy.Damage.BOOK_RELS) && !model.sheets.every(relOf)) {
      // it says which file is which sheet, and only one answer is possible if there is only one
      const files = Object.keys(model.worksheetHash);
      if (model.sheets.length === 1 && files.length === 1) {
        const [{rId}] = model.sheets;
        const rel = {Id: rId, Type: XLSX.RelType.Worksheet, Target: files[0].replace('xl/', '')};
        model.workbookRels = [...model.workbookRels.filter(({Id}) => Id !== rId), rel];
        relsById.set(rId, rel);
      } else if (damage.parts.get(lazy.Damage.BOOK_RELS).cause) {
        throw damage.errorOf(lazy.Damage.BOOK_RELS);
      }
    }

    // nobody sees the others
    const used = new Set();
    const lose = (worksheet, why) =>
      damage.others.push({worksheet, message: `The sheet is not in the workbook, because ${why}`});
    model.sheets.forEach(sheet => {
      const {name} = sheet;
      const rel = relOf(sheet);
      if (!rel) {
        lose(name, `${lazy.Damage.BOOK_RELS} has nothing about it`);
      } else {
        const path = lazy.WorkbookXform.pathOf(rel);
        used.add(path);
        if (damage.has(path) && /^xl\/worksheets\//.test(path)) throw damage.errorOf(path);
        if (rel.Type === XLSX.RelType.Worksheet && !model.worksheetHash[path]) {
          const why = hasPart(path) ? 'is not a sheet' : 'is missing';
          lose(name, `${damage.original(path)} ${why}`);
        }
      }
    });
    model.worksheets = model.worksheets.filter(({sheetNo}) => used.has(`xl/worksheets/sheet${sheetNo}.xml`));
    // the file that is written gets the usual one
    Object.keys(model.themes).forEach(name => {
      if (damage.has(`xl/theme/${name}.xml`)) delete model.themes[name];
    });

    // the parts that the workbook and the sheets speak of
    let files;
    const hasFile = name => {
      if (hasPart(name)) return true;
      if (!files) files = new Set(names.map(other => other.toLowerCase()));
      return files.has(name.toLowerCase());
    };
    const checkTarget = (base, {Type, Target, TargetMode}) => {
      if (!lazy.Damage.OF_BOOK.includes(Type) || !Target || TargetMode === 'External') return;
      const path = lazy.Targets.resolveTarget(base, Target);
      if (path && !hasFile(path)) damage.add(path, 'is missing');
    };
    (model.globalRels || []).forEach(rel => checkTarget('', rel));
    model.workbookRels.forEach(rel => checkTarget(lazy.Damage.BOOK, rel));
    model.worksheets.forEach(({sheetNo}) => {
      const {text = ''} = outsides[sheetNo] || {};
      // most sheets have none
      if (!text.includes(':id')) return;
      const rels = new Set((model.worksheetRels[sheetNo] || []).map(({Id}) => Id));
      const id = /:id\s*=\s*(?:"([^"]+)"|'([^']+)')/g;
      let match = id.exec(text);
      while (match && rels.has(match[1] || match[2])) match = id.exec(text);
      if (!match) return;
      const name = `xl/worksheets/_rels/sheet${sheetNo}.xml.rels`;
      damage.add(name, hasPart(name) ? 'has not all that the sheet needs' : 'is missing');
    });
  }

  // A link that is outside of the sheet has no cell. Excel does not write one
  _dropLinks(model, damage) {
    model.worksheets.forEach(worksheet => {
      if (!worksheet.hyperlinks || !worksheet.hyperlinks.length) return;
      const count = lazy.Hyperlinks.dropOutside(worksheet);
      if (!count) return;
      const what = count === 1 ? '1 link is' : `${count} links are`;
      damage.others.push({
        worksheet: this._sheetsOfParts(model)(`xl/worksheets/sheet${worksheet.sheetNo}.xml`),
        message: `${what} not in the workbook, because the sheet has no such cells`,
      });
    });
  }

  // A function that gives the name of the sheet that uses a part. Only a damaged file needs it
  _sheetsOfParts({workbookRels, sheets, worksheets, worksheetRels}) {
    let names;
    return name => {
      if (!names) names = this._findSheetsOfParts({workbookRels, sheets, worksheets, worksheetRels});
      return names.get(name);
    };
  }

  _findSheetsOfParts({workbookRels, sheets, worksheets, worksheetRels}) {
    const names = new Map();
    const pathById = new Map(workbookRels.map(rel => [rel.Id, lazy.WorkbookXform.pathOf(rel)]));
    const nameOf = new Map(sheets.map(({name, rId}) => [pathById.get(rId), name]));
    worksheets.forEach(({sheetNo}) => {
      const path = `xl/worksheets/sheet${sheetNo}.xml`;
      const add = name => {
        if (name && !names.has(name)) names.set(name, nameOf.get(path));
      };
      add(path);
      add(`xl/worksheets/_rels/sheet${sheetNo}.xml.rels`);
      (worksheetRels[sheetNo] || []).forEach(({Target}) => {
        const name = Target && lazy.Targets.resolveTarget(path, Target);
        add(name);
        if (name) add(name.replace(/[^/]*$/, '_rels/$&.rels'));
      });
    });
    return names;
  }

  // `fast`: the entries come from an engine, else from zip-reader.js. `getData` gives the bytes of one more
  // time, for the parts that only have to be kept
  async _loadEntries(entries, options, fast, getData, damage = new lazy.Damage.Damage()) {
    const texts = new Map();
    try {
      return await this._loadParts(entries, {options, fast, getData, damage, texts});
    } finally {
      texts.forEach(text => lazy.Xml.indexes.release(text));
    }
  }

  async _loadParts(entries, {options, fast, getData, damage, texts}) {
    const model = {
      worksheets: [],
      worksheetHash: {},
      worksheetRels: [],
      themes: {},
      media: [],
      mediaIndex: Object.create(null),
      drawings: {},
      drawingRels: {},
      comments: Object.create(null),
      tables: Object.create(null),
      vmlDrawings: Object.create(null),
      validationBudget: {},
      fast,
    };

    const outsides = {};
    // the tables that are in the models, all of them
    const plain = new Set();
    // a part that cannot be unpacked is the same as an empty one
    // and nobody unpacks it again, because its size may be a lie
    const readData = getData;
    const failed = new Set();
    getData = async name => {
      if (failed.has(name)) return Buffer.alloc(0);
      try {
        const data = await readData(name);
        if (!isDrawingPart(name) || lazy.Xml.isUsualDrawing(data.toString('latin1', 0, 1024))) return data;
        const text = data.toString();
        const usualText = lazy.Xml.usualDrawing(text);
        return usualText === text ? data : Buffer.from(usualText);
      } catch (error) {
        damage.fail(name, error);
        return Buffer.alloc(0);
      }
    };
    for (const entry of entries) {
      /* eslint-disable no-await-in-loop */
      if (!entry.dir) {
        let entryName = entry.name;
        if (entryName[0] === '/') {
          entryName = entryName.substr(1);
        }
        try {
          if (!fast || !this._takeBytes(entry, entryName, model, damage)) {
            const stream = await this._entryStream(entry, entryName, fast, outsides, damage);
            // there may be many tables, and most of them have nothing more
            const isPlain =
              stream.found && entryName.startsWith('xl/tables/') && lazy.ReadSheet.isPlainTable(stream.found.index);
            if (isPlain) plain.add(entryName);
            else if (Array.isArray(stream) && READ_TWICE.test(entryName)) this._readTwice(stream, texts, entryName);
            // nobody asks for the places of its elements
            else if (Array.isArray(stream) && isDrawingPart(entryName)) this._keepText(stream[0], texts, entryName);
            await this._processEntry(stream, model, entryName, {entry, options, fast, outsides, texts, damage});
          }
        } catch (error) {
          // another way to read it may do better
          if (error instanceof Refusal) throw error;
          failed.add(entryName);
          damage.fail(entryName, error);
        }
      }
    }

    const files = entries.filter(({dir}) => !dir).map(({name}) => lazy.PartNames.withoutSlash(name));
    this._checkParts(model, files, damage, outsides);
    await this._processOtherParts(model, files, getData, damage);
    // what is damaged is not kept, and it is the same as a part that is missing
    const names = files.filter(name => name === lazy.Damage.TYPES || !damage.has(name));
    this._dropLinks(model, damage);
    const {ignoreNodes} = options || {};
    let warnings;
    try {
      warnings = await lazy.PreserveRead.preserve(model, names, getData, {outsides, ignoreNodes, damage, texts, plain});
    } catch (error) {
      if (isLimit(error) || error instanceof Refusal) throw error;
      // the data does not need them
      [model, ...model.worksheets].forEach(item => delete item.preserved);
      warnings = new lazy.Warnings.Warnings();
      warnings.add('parts.all');
    }
    let cellPictures = [];
    try {
      if ((model.workbookRels || []).some(({Type}) => Type === XLSX.RelType.RichValue)) {
        cellPictures = await lazy.CellPictures.readCellPictures(model, names, getData);
      }
      if (names.includes(METADATA)) {
        model.dynamicArrays = lazy.DynamicArrays.readDynamic((await getData(METADATA)).toString());
      }
    } catch (error) {
      damage.fail(METADATA, error);
    }
    const sheetOf = this._sheetsOfParts(model);
    this.reconcile(model, options, damage);
    damage.warn(warnings, sheetOf);
    this._mediaSums = model.mediaSums;
    delete model.mediaSums;

    // apply model
    model.isFile = true;
    try {
      this.workbook.model = model;
    } catch (error) {
      // these already say what is wrong in the file
      const isClear = /^(?:Worksheet name|Cannot merge)/.test(error.message);
      if (isClear || isLimit(error) || error instanceof Refusal) throw error;
      // the last sheet that the workbook has is the one with the error
      const {sheetNo} = model.worksheets.filter(({id}) => this.workbook.getWorksheet(id)).pop() || {};
      throw damage.newError(sheetNo ? `xl/worksheets/sheet${sheetNo}.xml` : lazy.Damage.BOOK, 'cannot be read', error);
    }
    this.workbook.warnings = warnings.list;
    if (cellPictures.length) lazy.CellPictures.setCellPictures(this.workbook, cellPictures);
    if ((this.workbook._preserved || {}).pivotCaches) lazy.Pivots.fingerprint(this.workbook);
    if (this.workbook.worksheets.some(({_preserved}) => _preserved && _preserved.cells)) {
      lazy.Cells.printCells(this.workbook);
    }
    return this.workbook;
  }

  // =========================================================================
  // Write

  async addMedia(zip, model) {
    await Promise.all(
      model.media.map(async medium => {
        if (medium.type === 'image') {
          const filename = `xl/media/${medium.name}.${medium.extension}`;
          if (medium.filename) {
            const data = await fsReadFileAsync(medium.filename);
            return zip.append(data, {name: filename});
          }
          if (medium.buffer) {
            const {sum, name} = (this._mediaSums && this._mediaSums.get(medium.buffer)) || {};
            if (sum && model.fast) zip.expect(filename, sum, () => this._warnOfPicture(name));
            return zip.append(medium.buffer, {name: filename});
          }
          if (medium.base64) {
            const dataimg64 = medium.base64;
            const content = dataimg64.substring(dataimg64.indexOf(',') + 1);
            return zip.append(content, {name: filename, base64: true});
          }
        }
        throw new Error('Unsupported media');
      })
    );
  }

  _warnOfPicture(name) {
    const {workbook} = this;
    const message = `${name} ${lazy.Damage.WRONG_SUM}, so the picture may be another one`;
    if (!workbook.warnings) workbook.warnings = [];
    if (workbook.warnings.some(known => known.message === message)) return;
    workbook.warnings.push({feature: 'parts', count: 1, message});
  }

  addDrawings(zip, model) {
    if (!model.worksheets.some(({drawing}) => drawing)) return;
    const drawingXform = new lazy.DrawingXform();
    const relsXform = new lazy.RelationshipsXform();
    const newId = lazy.DrawingXform.newIds();

    model.worksheets.forEach(worksheet => {
      const {drawing} = worksheet;
      if (drawing) {
        drawingXform.prepare(drawing, {newId});
        let xml = drawingXform.toXml(drawing);
        zip.append(xml, {name: `xl/drawings/${drawing.name}.xml`});

        xml = relsXform.toXml(drawing.rels);
        zip.append(xml, {name: `xl/drawings/_rels/${drawing.name}.xml.rels`});
      }
    });
  }

  addCharts(zip, model) {
    model.charts.forEach(({name, xml}) => zip.append(xml, {name: `xl/charts/${name}`}));
  }

  addTables(zip, model) {
    if (!model.worksheets.some(({tables}) => tables.length)) return;
    const tableXform = new lazy.TableXform();

    model.worksheets.forEach(worksheet => {
      const {tables} = worksheet;
      tables.forEach(table => {
        tableXform.prepare(table, {});
        const tableXml = tableXform.toXml(table);
        zip.append(model.plan.tableXml(tableXml, table), {name: `xl/tables/${table.target}`});
        if (table.preservedRels) {
          const relsXml = new lazy.RelationshipsXform().toXml(table.preservedRels);
          zip.append(relsXml, {name: `xl/tables/_rels/${table.target}.rels`});
        }
      });
    });
  }

  addMetadata(zip, model) {
    if (model.metadata.length) zip.append(lazy.Metadata.toXml(model.metadata), {name: METADATA});
  }

  // charts, macros and all that came with the file and is not in the models
  addPreserved(zip, model) {
    const relsXform = new lazy.RelationshipsXform();
    (model.preservedParts || []).forEach(({name, data, rels}) => {
      zip.append(data, {name});
      if (rels.length) zip.append(relsXform.toXml(rels), {name: lazy.PreserveWrite.relsNameOf(name)});
    });
  }

  addPivotTables(zip, model) {
    if (!model.pivotTables.length) return;

    const pivotTable = model.pivotTables[0];

    const pivotCacheRecordsXform = new lazy.PivotCacheRecordsXform();
    const pivotCacheDefinitionXform = new lazy.PivotCacheDefinitionXform();
    const pivotTableXform = new lazy.PivotTableXform();
    const relsXform = new lazy.RelationshipsXform();

    // pivot cache records
    // --------------------------------------------------
    // copy of the source data.
    //
    // Note: cells in the columns of the source data which are part
    // of the "rows" or "columns" of the pivot table configuration are
    // replaced by references to their __cache field__ identifiers.
    // See "pivot cache definition" below.

    let xml = pivotCacheRecordsXform.toXml(pivotTable);
    zip.append(xml, {name: 'xl/pivotCache/pivotCacheRecords1.xml'});

    // pivot cache definition
    // --------------------------------------------------
    // cache source (source data):
    //    ref="A1:E7" on sheet="Sheet1"
    // cache fields:
    //    - 0: "A" (a1, a2, a3)
    //    - 1: "B" (b1, b2)
    //    - ...

    xml = pivotCacheDefinitionXform.toXml(pivotTable);
    zip.append(xml, {name: 'xl/pivotCache/pivotCacheDefinition1.xml'});

    xml = relsXform.toXml([
      {
        Id: 'rId1',
        Type: XLSX.RelType.PivotCacheRecords,
        Target: 'pivotCacheRecords1.xml',
      },
    ]);
    zip.append(xml, {name: 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels'});

    // pivot tables (on destination worksheet)
    // --------------------------------------------------
    // location: ref="A3:E15"
    // pivotFields
    // rowFields and rowItems
    // colFields and colItems
    // dataFields
    // pivotTableStyleInfo

    xml = pivotTableXform.toXml(pivotTable);
    zip.append(xml, {name: 'xl/pivotTables/pivotTable1.xml'});

    xml = relsXform.toXml([
      {
        Id: 'rId1',
        Type: XLSX.RelType.PivotCacheDefinition,
        Target: '../pivotCache/pivotCacheDefinition1.xml',
      },
    ]);
    zip.append(xml, {name: 'xl/pivotTables/_rels/pivotTable1.xml.rels'});
  }

  async addContentTypes(zip, model) {
    const xform = new lazy.ContentTypesXform();
    const xml = xform.toXml(model);
    zip.append(xml, {name: '[Content_Types].xml'});
  }

  async addApp(zip, model) {
    const xform = new lazy.AppXform();
    const {app} = model.preserved || {};
    const xml = lazy.PreserveWrite.merge(xform.toXml(model), app, lazy.PreserveWrite.rules.app);
    zip.append(xml, {name: 'docProps/app.xml'});
  }

  async addCore(zip, model) {
    const coreXform = new lazy.CoreXform();
    const {core} = model.preserved || {};
    const xml = lazy.PreserveWrite.merge(coreXform.toXml(model), core, lazy.PreserveWrite.rules.core);
    zip.append(xml, {name: 'docProps/core.xml'});
  }

  async addThemes(zip, model) {
    const name = 'xl/theme/theme1.xml';
    zip.append(lazy.PreserveWrite.themeOf(model) || lazy.theme1Xml, {name});
    const {themeRels = []} = model;
    if (!themeRels.length) return;
    zip.append(new lazy.RelationshipsXform().toXml(themeRels), {name: lazy.PreserveWrite.relsNameOf(name)});
  }

  async addOfficeRels(zip, model) {
    const xform = new lazy.RelationshipsXform();
    const {rootRels = []} = model;
    const nextId = idsAfter(rootRels);
    const xml = xform.toXml([
      {Id: nextId(), Type: XLSX.RelType.OfficeDocument, Target: 'xl/workbook.xml'},
      {Id: nextId(), Type: XLSX.RelType.CoreProperties, Target: 'docProps/core.xml'},
      {Id: nextId(), Type: XLSX.RelType.ExtenderProperties, Target: 'docProps/app.xml'},
      ...rootRels,
    ]);
    zip.append(xml, {name: '_rels/.rels'});
  }

  async addWorkbookRels(zip, model) {
    const nextId = idsAfter(model.preservedRels || []);
    const relationships = [
      {Id: nextId(), Type: XLSX.RelType.Styles, Target: 'styles.xml'},
      {Id: nextId(), Type: XLSX.RelType.Theme, Target: 'theme/theme1.xml'},
    ];
    if (model.sharedStrings.count) {
      relationships.push({
        Id: nextId(),
        Type: XLSX.RelType.SharedStrings,
        Target: 'sharedStrings.xml',
      });
    }
    if ((model.pivotTables || []).length) {
      const pivotTable = model.pivotTables[0];
      pivotTable.rId = nextId();
      relationships.push({
        Id: pivotTable.rId,
        Type: XLSX.RelType.PivotCacheDefinition,
        Target: 'pivotCache/pivotCacheDefinition1.xml',
      });
    }
    model.worksheets.forEach(worksheet => {
      worksheet.rId = nextId();
      relationships.push({
        Id: worksheet.rId,
        Type: XLSX.RelType.Worksheet,
        Target: `worksheets/sheet${worksheet.id}.xml`,
      });
    });
    model.externalReferences = [];
    (model.preservedRels || []).forEach(({Id = nextId(), Type, Target, TargetMode, sheet, cache}) => {
      if (sheet) sheet.rId = Id;
      if (cache) cache.rId = Id;
      if (Type === XLSX.RelType.ExternalLink) model.externalReferences.push(Id);
      relationships.push(TargetMode ? {Id, Type, Target, TargetMode} : {Id, Type, Target});
    });
    if (model.metadata.length) {
      relationships.push({Id: nextId(), Type: XLSX.RelType.SheetMetadata, Target: 'metadata.xml'});
    }
    const xform = new lazy.RelationshipsXform();
    const xml = xform.toXml(relationships);
    zip.append(xml, {name: 'xl/_rels/workbook.xml.rels'});
  }

  async addSharedStrings(zip, model) {
    if (model.sharedStrings && model.sharedStrings.count) {
      if (model.fast) {
        zip.appendStrings(model.sharedStrings, {name: 'xl/sharedStrings.xml'});
        return;
      }
      zip.append(model.sharedStrings.xml, {name: 'xl/sharedStrings.xml'});
    }
  }

  async addStyles(zip, model) {
    const {xml} = model.styles;
    if (xml) {
      const {styles = {}} = model.preserved || {};
      const all = model.useStyles
        ? lazy.PreserveWrite.merge(xml, styles.elements, lazy.PreserveWrite.rules.styleSheet)
        : xml;
      zip.append(all, {name: 'xl/styles.xml'});
    }
  }

  async addWorkbook(zip, model) {
    const xform = new lazy.WorkbookXform();
    const xml = lazy.PreserveWrite.merge(
      xform.toXml(model),
      model.plan.workbookElements(),
      lazy.PreserveWrite.rules.workbook
    );
    zip.append(xml, {name: 'xl/workbook.xml'});
  }

  async addWorksheets(zip, model) {
    // preparation phase
    const worksheetXform = model.fast ? new lazy.FastWrite.FastWorksheetXform() : new lazy.WorksheetXform();
    const relationshipsXform = new lazy.RelationshipsXform();

    // write sheets
    model.worksheets.forEach(worksheet => {
      let xmlStream = new lazy.XmlStream();
      worksheetXform.render(xmlStream, worksheet);
      const name = `xl/worksheets/sheet${worksheet.id}.xml`;
      const {merge, rules} = lazy.PreserveWrite;
      const xml = merge(xmlStream.xml, worksheet.keep && worksheet.keep.elements, rules.worksheet);
      if (model.fast) {
        zip.appendSheet(xml, worksheet.rows, {name});
      } else {
        zip.append(xml, {name});
      }

      if (worksheet.rels && worksheet.rels.length) {
        xmlStream = new lazy.XmlStream();
        relationshipsXform.render(xmlStream, worksheet.rels);
        zip.append(xmlStream.xml, {name: `xl/worksheets/_rels/sheet${worksheet.id}.xml.rels`});
      }

      if (worksheet.comments.length > 0) {
        xmlStream = new lazy.XmlStream();
        const commentsXform = new lazy.CommentsXform();
        commentsXform.hasCodes = model.hasCodes;
        commentsXform.render(xmlStream, worksheet);
        zip.append(xmlStream.xml, {name: `xl/comments${worksheet.id}.xml`});
      }
      if (worksheet.legacyDrawing) {
        xmlStream = new lazy.XmlStream();
        new lazy.VmlNotesXform().render(xmlStream, worksheet);
        const vmlName = `xl/drawings/vmlDrawing${worksheet.id}.vml`;
        zip.append(model.plan.vmlOf(worksheet, xmlStream.xml), {name: vmlName});
        const {vmlRels} = worksheet.keep || {};
        if (vmlRels) zip.append(relationshipsXform.toXml(vmlRels), {name: lazy.PreserveWrite.relsNameOf(vmlName)});
      }
    });
  }

  _finalize(zip) {
    return new Promise((resolve, reject) => {
      zip.on('finish', () => {
        resolve(this);
      });
      zip.on('error', reject);
      zip.finalize();
    });
  }

  // what makes the parts of the charts of the API. Undefined if there are none
  _makeCharts(model) {
    const {worksheets, ownChartsheets = []} = model;
    if (!ownChartsheets.length && !worksheets.some(({charts}) => charts && charts.length)) return undefined;
    const parts = new lazy.Parts.ChartParts({
      workbook: this.workbook,
      date1904: model.properties.date1904,
      tablesOf: () =>
        worksheets.flatMap(({id, tables}) =>
          tables.map(table => ({worksheet: this.workbook.getWorksheet(id), table}))
        ),
      read: lazy.CellValues.readCells,
    });
    parts.fillSheets(ownChartsheets);
    return parts;
  }

  prepareModel(model, options) {
    // what names a sheet or a table that has another name now, or is gone. Undefined if nothing does
    const {formerNames, lostTables} = model;
    const hasFormer = (!!formerNames && formerNames.length > 0) || (!!lostTables && lostTables.length > 0);
    const sheetNames = (model.sheetNames = hasFormer ? lazy.FormerNames.SheetNames.of(model) : undefined);
    if (sheetNames) sheetNames.changeModel(model);

    // ensure following properties have sane values. A file without its xl/workbook.xml has none
    model.properties = model.properties || {};
    model.calcProperties = model.calcProperties || {};
    model.creator = model.creator || 'ExcelJS';
    model.lastModifiedBy = model.lastModifiedBy || 'ExcelJS';
    model.created = model.created || new Date();
    model.modified = model.modified || new Date();

    model.useSharedStrings = options.useSharedStrings !== undefined ? options.useSharedStrings : true;
    model.useStyles = options.useStyles !== undefined ? options.useStyles : true;

    // add a style manager to handle cell formats, fonts, etc.
    model.styles = model.useStyles ? new lazy.StylesXform(true) : new lazy.StylesXform.Mock();
    model.styles.useFile(model);

    // prepare all of the things before the render
    const workbookXform = new lazy.WorkbookXform();
    const worksheetXform = model.fast
      ? new lazy.FastWrite.FastWorksheetXform(model.worksheets.map(({rows}) => rows.worksheet))
      : new lazy.WorksheetXform();

    lazy.PreserveWrite.prepareWorkbook(model, options, this.workbook);
    const {hasCodes: hadCodes = false} = model.preserved || {};
    model.hasCodes = options.controlCharacters === undefined ? hadCodes : options.controlCharacters;
    model.styles.hasComplements = lazy.PreserveWrite.hasComplements(model);

    // Manage the shared strings
    model.sharedStrings = model.fast
      ? new lazy.FastWrite.StringTable(lazy.FastWrite.countSpecial(model.worksheets), engines.engine.joinPieces)
      : new lazy.SharedStringsXform();
    model.sharedStrings.phonetics = model.phonetics;
    if (model.hasCodes) {
      const {phoneticsWith} = require('./control-characters');
      model.sharedStrings.phonetics = phoneticsWith(model.phonetics);
    }
    model.plan.addMacroTexts();

    workbookXform.prepare(model);

    // Excel writes in all the selected sheets at once, so a hidden one must not be selected
    if (model.worksheets.some(({state = 'visible'}) => state === 'visible')) {
      model.worksheets.forEach(worksheet => {
        const {state = 'visible', views} = worksheet;
        if (state !== 'visible' && views && views.some(({tabSelected}) => tabSelected)) {
          worksheet.views = views.map(view => ({...view, tabSelected: false}));
        }
      });
    }

    const worksheetOptions = {
      // without them the texts go into the cells
      sharedStrings: model.useSharedStrings ? model.sharedStrings : undefined,
      styles: model.styles,
      date1904: model.properties.date1904,
      drawingsCount: 0,
      media: model.media,
      // a cell can only have a picture of the workbook
      cellPictures: model.media.length ? new lazy.CellPictures.CellPictures(model.media, model.plan) : NO_CELL_PICTURES,
      sheetNames,
    };
    // each cell looks at these options, so what few workbooks need is there only for them
    if (model.plan.lostFormulas) worksheetOptions.lost = model.plan.lostFormulas;
    worksheetOptions.dynamicArrays = model.dynamicArrays = new lazy.DynamicArrays.DynamicArrays(model.plan.metadata);
    worksheetOptions.drawings = model.drawings = [];
    worksheetOptions.charts = this._makeCharts(model);
    model.charts = worksheetOptions.charts ? worksheetOptions.charts.list : [];
    worksheetOptions.commentRefs = model.commentRefs = [];
    let tableCount = 0;
    model.tables = [];
    model.worksheets.forEach(worksheet => {
      // assign unique filenames to tables. Two sheets with the same model have the same tables
      worksheet.tables = worksheet.tables.map(table => {
        tableCount++;
        return toFileTable(table, `table${tableCount}.xml`, worksheet.keep);
      });
      model.tables.push(...worksheet.tables);

      worksheetXform.prepare(worksheet, worksheetOptions);
      model.plan.prepareNotes(worksheet);
    });
    model.plan.numberTables(model.tables);

    if (model.tables.length) lazy.TableNames.setFileNames(model.tables);
    const {dynamicArrays, cellPictures} = worksheetOptions;
    const lists = [
      dynamicArrays.isUsed ? lazy.DynamicArrays.DYNAMIC_ARRAYS : undefined,
      cellPictures.metadata,
    ].filter(Boolean);
    const {metadata} = model.plan;
    if (metadata) lists.forEach(list => metadata.add(list));
    // what oxcel writes if the file had none
    model.metadata = metadata ? [] : lists;
    model.cellPictures = cellPictures;
    lazy.PreserveWrite.prepareParts(model);
    cellPictures.addTo(model);

    // TODO: workbook drawing list
  }

  async write(stream, options) {
    const {zip, model} = this._startZip(options || {});
    zip.pipe(stream);
    await this._addParts(zip, model);
    return this._finalize(zip);
  }

  async _addParts(zip, model) {
    await this.addContentTypes(zip, model);
    await this.addOfficeRels(zip, model);
    await this.addWorkbookRels(zip, model);
    await this.addWorksheets(zip, model);
    await this.addSharedStrings(zip, model); // always after worksheets
    await this.addDrawings(zip, model);
    this.addCharts(zip, model);
    await this.addTables(zip, model);
    await this.addPivotTables(zip, model);
    await this.addPreserved(zip, model);
    this.addMetadata(zip, model);
    await Promise.all([this.addThemes(zip, model), this.addStyles(zip, model)]);
    await this.addMedia(zip, model);
    await Promise.all([this.addApp(zip, model), this.addCore(zip, model)]);
    await this.addWorkbook(zip, model);
    const {unsure} = model.sheetNames ? model.sheetNames.count : {};
    if (unsure) {
      model.plan.warnings.add('formulas.names', undefined, unsure);
      model.plan.finish();
    }
  }

  // Takes the content of the workbook, all before the first `await`: what the user changes later
  // is not in the file
  _startZip(options) {
    const undos = [];
    try {
      this.workbook.worksheets.forEach(worksheet => {
        if (worksheet.getTables().length) lazy.SpliceTables.settleTables(worksheet, undos);
      });
      return this._takeContent(options);
    } finally {
      undos.reverse().forEach(undo => undo());
    }
  }

  _takeContent(options) {
    const {workbook} = this;
    const {engine, strict} = engines;
    let zip;
    let model;
    if (engine) {
      const level = lazy.FastWrite.levelOf(options.zip);
      const isKnown = ({buffer}) => !buffer || typeof buffer === 'string' || toBytes(buffer);
      if (level !== undefined && workbook.media.every(isKnown) && workbook._hasPlainModels()) {
        zip = new lazy.FastWrite.FastZipWriter(engine, level);
        model = workbook._modelWith(worksheet =>
          Object.assign(worksheet._modelWithoutRows(), {
            rows: {worksheet},
            dimensions: lazy.FastWrite.dimensionsOf(worksheet),
          })
        );
        model.fast = true;
      } else if (strict) {
        throw new Refusal('no engine can write this');
      }
    }
    if (!zip) {
      zip = new lazy.ZipStream.ZipWriter(options.zip);
      ({model} = workbook);
    }
    this.prepareModel(model, options);
    // the model says "Unknown" for them, as in ExcelJS
    workbook._emptyNames().forEach(name => (model[name] = ''));
    return {zip, model};
  }

  async writeFile(filename, options) {
    // before the file is opened, for that makes it empty
    options = lazy.PreserveWrite.optionsFor(filename, options);
    const stream = fs.createWriteStream(filename);

    return new Promise((resolve, reject) => {
      stream.on('finish', () => {
        resolve();
      });
      stream.on('error', error => {
        reject(error);
      });

      this.write(stream, options)
        .then(() => {
          stream.end();
        })
        .catch(err => {
          reject(err);
        });
    });
  }

  async writeBuffer(options) {
    // a user may have another `write`
    if (this.write === XLSX.prototype.write) {
      const {zip, model} = this._startZip(options || {});
      await this._addParts(zip, model);
      return zip.generate();
    }
    const stream = new lazy.StreamBuf();
    await this.write(stream, options);
    return stream.read();
  }
}

XLSX.RelType = require('./rel-type');

module.exports = XLSX;
