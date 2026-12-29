// How XLSX of xlsx.js makes a file. Its methods are those of XLSX
const fs = require('fs');

const toBytes = require('../utils/to-bytes');
const otherFormat = require('../utils/other-format');

const engines = require('../engine');
const {Refusal} = require('../engine/types');
const RelType = require('./rel-type');
const Plan = require('./plan');
const {relsNameOf} = require('./targets');
const lazy = require('../utils/lazy')({
  ZipStream: () => require('../utils/zip-stream'),
  XmlStream: () => require('../utils/xml-stream'),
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
  theme1Xml: () => require('./xml/theme1'),
  Damage: () => require('./damage'),
  FastWrite: () => require('./fast-write'),
  Encrypted: () => require('./encrypted'),
  TableNames: () => require('../doc/table-names'),
  OdsWrite: () => require('../ods/write'),
  SpliceTables: () => require('../doc/splice-tables'),
  Metadata: () => require('./metadata'),
  DynamicArrays: () => require('./dynamic-arrays'),
  FormerNames: () => require('../doc/former-names'),
  CellPictures: () => require('./cell-pictures'),
  Parts: () => require('./chart/parts'),
  CellValues: () => require('./chart/cell-values'),
});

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

// If the part with the checkboxes of the cells goes to the file too
const hasComplements = ({preserved}) =>
  ((preserved && preserved.rels) || []).some(({Type, part}) => part && Type === RelType.FeaturePropertyBag);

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

class Writer {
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
    if (model.metadata.length) zip.append(lazy.Metadata.toXml(model.metadata), {name: lazy.Metadata.PART});
  }

  // charts, macros and all that came with the file and is not in the models
  addPreserved(zip, model) {
    const relsXform = new lazy.RelationshipsXform();
    (model.preservedParts || []).forEach(({name, data, rels}) => {
      zip.append(data, {name});
      if (rels.length) zip.append(relsXform.toXml(rels), {name: relsNameOf(name)});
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
        Type: RelType.PivotCacheRecords,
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
        Type: RelType.PivotCacheDefinition,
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
    const xml = Plan.merge(xform.toXml(model), app, 'app');
    zip.append(xml, {name: 'docProps/app.xml'});
  }

  async addCore(zip, model) {
    const coreXform = new lazy.CoreXform();
    const {core} = model.preserved || {};
    const xml = Plan.merge(coreXform.toXml(model), core, 'core');
    zip.append(xml, {name: 'docProps/core.xml'});
  }

  async addThemes(zip, model) {
    const name = 'xl/theme/theme1.xml';
    zip.append(Plan.themeOf(model) || lazy.theme1Xml, {name});
    const {themeRels = []} = model;
    if (!themeRels.length) return;
    zip.append(new lazy.RelationshipsXform().toXml(themeRels), {name: relsNameOf(name)});
  }

  async addOfficeRels(zip, model) {
    const xform = new lazy.RelationshipsXform();
    const {rootRels = []} = model;
    const nextId = idsAfter(rootRels);
    const xml = xform.toXml([
      {Id: nextId(), Type: RelType.OfficeDocument, Target: 'xl/workbook.xml'},
      {Id: nextId(), Type: RelType.CoreProperties, Target: 'docProps/core.xml'},
      {Id: nextId(), Type: RelType.ExtenderProperties, Target: 'docProps/app.xml'},
      ...rootRels,
    ]);
    zip.append(xml, {name: '_rels/.rels'});
  }

  async addWorkbookRels(zip, model) {
    const nextId = idsAfter(model.preservedRels || []);
    const relationships = [
      {Id: nextId(), Type: RelType.Styles, Target: 'styles.xml'},
      {Id: nextId(), Type: RelType.Theme, Target: 'theme/theme1.xml'},
    ];
    if (model.sharedStrings.count) {
      relationships.push({
        Id: nextId(),
        Type: RelType.SharedStrings,
        Target: 'sharedStrings.xml',
      });
    }
    if ((model.pivotTables || []).length) {
      const pivotTable = model.pivotTables[0];
      pivotTable.rId = nextId();
      relationships.push({
        Id: pivotTable.rId,
        Type: RelType.PivotCacheDefinition,
        Target: 'pivotCache/pivotCacheDefinition1.xml',
      });
    }
    model.worksheets.forEach(worksheet => {
      worksheet.rId = nextId();
      relationships.push({
        Id: worksheet.rId,
        Type: RelType.Worksheet,
        Target: `worksheets/sheet${worksheet.id}.xml`,
      });
    });
    model.externalReferences = [];
    (model.preservedRels || []).forEach(({Id = nextId(), Type, Target, TargetMode, sheet, cache}) => {
      if (sheet) sheet.rId = Id;
      if (cache) cache.rId = Id;
      if (Type === RelType.ExternalLink) model.externalReferences.push(Id);
      relationships.push(TargetMode ? {Id, Type, Target, TargetMode} : {Id, Type, Target});
    });
    if (model.metadata.length) {
      relationships.push({Id: nextId(), Type: RelType.SheetMetadata, Target: 'metadata.xml'});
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
        ? Plan.merge(xml, styles.elements, 'styleSheet')
        : xml;
      zip.append(all, {name: 'xl/styles.xml'});
    }
  }

  async addWorkbook(zip, model) {
    const xform = new lazy.WorkbookXform();
    const xml = Plan.merge(xform.toXml(model), model.plan.workbookElements(), 'workbook');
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
      const xml = Plan.merge(xmlStream.xml, worksheet.keep && worksheet.keep.elements, 'worksheet');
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
        if (vmlRels) zip.append(relationshipsXform.toXml(vmlRels), {name: relsNameOf(vmlName)});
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

    Plan.prepareWorkbook(model, options, this.workbook);
    const {hasCodes: hadCodes = false} = model.preserved || {};
    model.hasCodes = options.controlCharacters === undefined ? hadCodes : options.controlCharacters;
    model.styles.hasComplements = hasComplements(model);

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
    model.plan.prepareParts(model);
    cellPictures.addTo(model);

    // TODO: workbook drawing list
  }

  // the zip of an .ods, with all its parts
  _startOds({password, zip: zipOptions}) {
    if (password !== undefined) throw new Error('oxcel does not write an .ods with a password. Only an .xlsx can have one');
    const zip = new lazy.ZipStream.ZipWriter(zipOptions);
    return otherFormat(lazy.OdsWrite, '.ods').addParts(this.workbook, zip);
  }

  async write(stream, options) {
    if (Plan.isOds(options)) {
      const own = this._startOds(options);
      own.pipe(stream);
      return this._finalize(own);
    }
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
    const {password} = options;
    if (password !== undefined) lazy.Encrypted.checkPassword(options);
    const undos = [];
    try {
      this.workbook.worksheets.forEach(worksheet => {
        if (worksheet.getTables().length) lazy.SpliceTables.settleTables(worksheet, undos);
      });
      const taken = this._takeContent(options);
      if (password !== undefined) {
        const {zip} = taken;
        const bytes = zip.generate.bind(zip);
        zip.generate = async () => lazy.Encrypted.encrypt(await bytes(), password);
      }
      return taken;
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
    options = Plan.optionsFor(filename, options);
    if (options && options.password !== undefined) lazy.Encrypted.checkPassword(options);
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
}

module.exports = Writer.prototype;
