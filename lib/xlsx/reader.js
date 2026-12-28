/* eslint-disable max-classes-per-file */
// How XLSX of xlsx.js reads a file. Its methods are those of XLSX
const fs = require('fs');

const utils = require('../utils/utils');
const toBytes = require('../utils/to-bytes');
const otherFormat = require('../utils/other-format');

const engines = require('../engine');
const {checkSizes, checkKept, isLimit} = require('../engine/limits');
const {Refusal} = require('../engine/types');
const RelType = require('./rel-type');
const lazy = require('../utils/lazy')({
  ZipReader: () => require('../utils/zip-reader'),
  Stream: () => require('stream'),
  StreamBuf: () => require('../utils/stream-buf'),
  CutZip: () => require('../utils/cut-zip'),
  BrowserBufferDecode: () => require('../utils/browser-buffer-decode'),
  StylesXform: () => require('./xform/style/styles-xform'),
  CoreXform: () => require('./xform/core/core-xform'),
  SharedStringsXform: () => require('./xform/strings/shared-strings-xform'),
  RelationshipsXform: () => require('./xform/core/relationships-xform'),
  AppXform: () => require('./xform/core/app-xform'),
  WorkbookXform: () => require('./xform/book/workbook-xform'),
  WorksheetXform: () => require('./xform/sheet/worksheet-xform'),
  DrawingXform: () => require('./xform/drawing/drawing-xform'),
  TableXform: () => require('./xform/table/table-xform'),
  CommentsXform: () => require('./xform/comment/comments-xform'),
  VmlNotesXform: () => require('./xform/comment/vml-notes-xform'),
  Xml: () => require('./keep/xml'),
  Warnings: () => require('./keep/warnings'),
  Damage: () => require('./damage'),
  Incomplete: () => require('./incomplete'),
  FastRead: () => require('./fast-read'),
  Zip: () => require('../engine/zip'),
  Xls: () => require('../xls'),
  Xlsb: () => require('../xlsb'),
  Ods: () => require('../ods'),
  Encrypted: () => require('./encrypted'),
  Hyperlinks: () => require('./hyperlinks'),
  PreserveRead: () => require('./preserve-read'),
  Targets: () => require('./targets'),
  DynamicArrays: () => require('./dynamic-arrays'),
  CellPictures: () => require('./cell-pictures'),
  PartNames: () => require('./part-names'),
  ReadSheet: () => require('./keep/read-sheet'),
  FastSax: () => require('../utils/fast-sax'),
  Encoding: () => require('./encoding'),
  Strict: () => require('./strict'),
  Notes: () => require('./keep/notes'),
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

// The first file of an .ods is `mimetype`. Those of Excel start with [Content_Types].xml or another name
// not in the usual file for a browser. There the names of the files tell it
const isOds = data => !!lazy.Ods.isOds && lazy.Ods.isOds(data);
const hasMimetype = data => data[30] === 0x6d && data[31] === 0x69 && isOds(data);

// one whose first file is another one
class IsOds extends Error {}
const IS_OFFICE = /^xl\/|^\[Content_Types\]\.xml$/i;

// The files of a zip with the names of part-names.js
const renameFiles = (files, {names, contents, removed = new Set()}) =>
  files
    .filter(({name, dir}) => !dir && !removed.has(lazy.PartNames.withoutSlash(name)))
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

const DRAWING = /^xl\/drawings\/[a-zA-Z0-9]+\.xml$/;
const isDrawingPart = name => name.startsWith('xl/drawings/') && DRAWING.test(name);

const isOfSheets = ({Type}) => lazy.Damage.OF_SHEETS.includes(Type);

class Reader {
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
      [RelType.Comments, [model.comments, () => new lazy.CommentsXform()]],
      [RelType.VmlDrawing, [model.vmlDrawings, () => new lazy.VmlNotesXform()]],
      [RelType.Table, [model.tables, () => new lazy.TableXform()]],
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
      const bytes = toBytes(buffer);
      const streams = lazy.Encrypted.streamsOf(bytes);
      if (streams) return this._loadEncrypted(streams, options);
      return lazy.Xls.load(this.workbook, bytes, readLimits(options || {}), options);
    }
    if (isZip(buffer) ? hasMimetype(buffer) : buffer instanceof ArrayBuffer && isOds(buffer)) {
      return lazy.Ods.load(this.workbook, buffer, options);
    }
    try {
      return await this._loadZip(buffer, options);
    } catch (error) {
      if (error instanceof IsOds) return otherFormat(lazy.Ods, '.ods').load(this.workbook, buffer, options);
      const mayLack = options && options.allowIncomplete === true && !process.browser && !isLimit(error);
      const bytes = mayLack && toBytes(buffer);
      if (!bytes) throw error;
      return lazy.Incomplete.load(this, bytes, options, error);
    }
  }

  async _loadEncrypted(streams, options) {
    const {bytes, isChanged} = await lazy.Encrypted.decrypt(streams, (options || {}).password);
    await this.load(bytes, {...options, base64: false});
    if (isChanged) this.workbook.warnings.push(lazy.Encrypted.changedWarning());
    return this.workbook;
  }

  async _loadZip(buffer, options) {
    const {engine, strict} = engines;
    let damage = new lazy.Damage.Damage(!!(options && options.checkParts));
    let refusal;
    const follow = plan => {
      const {original} = damage;
      damage.original = original ? name => original(plan.original(name)) : plan.original;
      damage.changed = new Set([...damage.changed].map(name => plan.names.get(name) || name));
    };
    // an .xlsb becomes the .xlsx that Excel would write. All others have xl/workbook.xml
    const fromBinary = async (entries, getData) => {
      const names = entries.filter(({dir}) => !dir).map(({name}) => lazy.PartNames.withoutSlash(name));
      if (names.includes('content.xml') && !names.some(name => IS_OFFICE.test(name))) throw new IsOds();
      if (names.includes(lazy.Damage.BOOK) || !names.some(name => /\.bin$/i.test(name))) return undefined;
      const plan = await otherFormat(lazy.Xlsb, '.xlsb').convert(names, getData, ((options && options.filled) || {}).only).catch(error => {
        if (!(error instanceof lazy.Xlsb.BadRecord)) throw error;
        throw damage.newError('xl/workbook.bin', 'cannot be read', error);
      });
      if (plan) {
        follow(plan);
        plan.failed.forEach(([name, error]) => damage.fail(name, error));
        plan.lost.forEach(([feature, ...rest]) => damage.lost.push([`${feature}.xlsb`, ...rest]));
      }
      return plan;
    };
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
      if (plan) follow(plan);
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
          await again(await fromBinary(entries, lazy.FastRead.unpacker(bytes)));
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
    const converted = await fromBinary(files, getData);
    if (converted) setFiles(renameFiles(files, converted));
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
        const rel = {Id: rId, Type: RelType.Worksheet, Target: files[0].replace('xl/', '')};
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
        if (rel.Type === RelType.Worksheet && !model.worksheetHash[path]) {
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
      if ((model.workbookRels || []).some(({Type}) => Type === RelType.RichValue)) {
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
}

module.exports = Reader.prototype;
