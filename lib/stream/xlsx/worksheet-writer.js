const _ = require('../../utils/under-dash');

const RelType = require('../../xlsx/rel-type');

const colCache = require('../../utils/col-cache');
const lazyOf = require('../../utils/lazy');
const RangeIndex = require('../../utils/range-index');
const Dimensions = require('../../doc/range');
const headerFooterOf = require('../../doc/header-footer');

const Row = require('../../doc/row');
const Column = require('../../doc/column');

const SheetRelsWriter = require('./sheet-rels-writer');
const DataValidations = require('../../doc/data-validations');
const {SheetPacker} = require('../../xlsx/fast-write');

const lazy = lazyOf({
  Chart: () => require('../../doc/chart'),
  Encryptor: () => require('../../utils/encryptor'),
  SheetCommentsWriter: () => require('./sheet-comments-writer'),
});

// Cells that go to the engine at a time. The first ones go early, and then it is twice as many each
// time up to the last number: more cells at a time make a smaller file
const FIRST_CELLS = 4096;
const CELLS = 32768;

// ============================================================================================
// Xforms
const ListXform = require('../../xlsx/xform/list-xform');

// since prepare and render are functional, we can use singletons. Most sheets need only some of them
const xform = lazyOf({
  dataValidations: () => new (require('../../xlsx/xform/sheet/data-validations-xform'))(),
  sheetProperties: () => new (require('../../xlsx/xform/sheet/sheet-properties-xform'))(),
  sheetFormatProperties: () => new (require('../../xlsx/xform/sheet/sheet-format-properties-xform'))(),
  columns: () => new ListXform({tag: 'cols', length: false, childXform: new (require('../../xlsx/xform/sheet/col-xform'))()}),
  row: () => new (require('../../xlsx/xform/sheet/row-xform'))(),
  hyperlinks: () => new ListXform({tag: 'hyperlinks', length: false, childXform: new (require('../../xlsx/xform/sheet/hyperlink-xform'))()}),
  sheetViews: () => new ListXform({tag: 'sheetViews', length: false, childXform: new (require('../../xlsx/xform/sheet/sheet-view-xform'))()}),
  sheetProtection: () => new (require('../../xlsx/xform/sheet/sheet-protection-xform'))(),
  pageMargins: () => new (require('../../xlsx/xform/sheet/page-margins-xform'))(),
  pageSeteup: () => new (require('../../xlsx/xform/sheet/page-setup-xform'))(),
  autoFilter: () => new (require('../../xlsx/xform/sheet/auto-filter-xform'))(),
  picture: () => new (require('../../xlsx/xform/sheet/picture-xform'))(),
  conditionalFormattings: () => new (require('../../xlsx/xform/sheet/cf/conditional-formattings-xform'))(),
  headerFooter: () => new (require('../../xlsx/xform/sheet/header-footer-xform'))(),
  rowBreaks: () => new (require('../../xlsx/xform/sheet/row-breaks-xform'))(),
  extLst: () => new (require('../../xlsx/xform/sheet/ext-lst-xform'))(),
});

// ============================================================================================

class WorksheetWriter {
  constructor(options) {
    // in a workbook, each sheet will have a number
    this.id = options.id;

    // and a name
    this.name = options.name || `Sheet${this.id}`;

    // add a state
    this.state = options.state || 'visible';

    // rows are stored here while they need to be worked on.
    // when they are committed, they will be deleted.
    this._openRows = [];

    // column definitions
    this._columns = null;

    // column keys (addRow convenience): key ==> this._columns index
    this._keys = Object.create(null);

    // keep a record of all row and column pageBreaks
    this._merges = [];
    // ignore cell instruction
    this._merges.add = this._merges.addCell = () => {};
    this._mergeIndex = new RangeIndex();

    // keep record of all hyperlinks
    this._sheetRelsWriter = new SheetRelsWriter(options);

    // the first note makes it
    this._commentsWriter = undefined;

    // keep a record of dimensions
    this._dimensions = new Dimensions();

    // first uncommitted row
    this._rowZero = 1;

    // committed flag
    this.committed = false;

    // for data validations
    this.dataValidations = new DataValidations();

    // for sharing formulae
    this._formulae = {};
    this._siFormulae = 0;
    // see ../../xlsx/filled-cells.js
    this._filled = undefined;

    // keep a record of conditionalFormattings
    this.conditionalFormatting = [];

    // keep a record of all row and column pageBreaks
    this.rowBreaks = [];

    // for default row height, outline levels, etc
    this.properties = Object.assign(
      {},
      {
        defaultRowHeight: 15,
        dyDescent: 55,
        outlineLevelCol: 0,
        outlineLevelRow: 0,
      },
      options.properties
    );

    this.headerFooter = headerFooterOf(options.headerFooter);

    // for all things printing
    this.pageSetup = Object.assign(
      {},
      {
        margins: {left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3},
        orientation: 'portrait',
        horizontalDpi: 4294967295,
        verticalDpi: 4294967295,
        fitToPage: !!(
          options.pageSetup &&
          (options.pageSetup.fitToWidth || options.pageSetup.fitToHeight) &&
          !options.pageSetup.scale
        ),
        pageOrder: 'downThenOver',
        blackAndWhite: false,
        draft: false,
        cellComments: 'None',
        errors: 'displayed',
        scale: 100,
        fitToWidth: 1,
        fitToHeight: 1,
        paperSize: undefined,
        showRowColHeaders: false,
        showGridLines: false,
        horizontalCentered: false,
        verticalCentered: false,
        rowBreaks: null,
        colBreaks: null,
      },
      options.pageSetup
    );

    // using shared strings creates a smaller xlsx file but may use more memory
    this.useSharedStrings = options.useSharedStrings || false;

    this._workbook = options.workbook;

    this.hasComments = false;

    // views
    this._views = options.views || [];

    // auto filter
    this.autoFilter = options.autoFilter || null;

    this._media = [];

    this._charts = [];
    // the cells of this sheet that a chart is about, if there are some, see ChartsWriter
    this._chartAreas = undefined;

    // worksheet protection
    this.sheetProtection = null;

    // This makes the place of the sheet in the zip. What comes before the rows is written with the
    // first one, so that it can still change
    this._stream = this.stream;

    this.startedData = false;
  }

  get name() {
    return this._name;
  }

  set name(name) {
    const before = this._name;
    this._name = name;
    if (before !== undefined && before !== name) this._workbook._rememberName(before, this);
  }

  get workbook() {
    return this._workbook;
  }

  get stream() {
    if (!this._stream) {
      // eslint-disable-next-line no-underscore-dangle
      this._stream = this._workbook._openStream(`/xl/worksheets/sheet${this.id}.xml`);

      // pause stream to prevent 'data' events
      this._stream.pause();
    }
    return this._stream;
  }

  // destroy - not a valid operation for a streaming writer
  // even though some streamers might be able to, it's a bad idea.
  destroy() {
    throw new Error('Invalid Operation: destroy');
  }

  commit() {
    if (this.committed) {
      return;
    }
    // commit all rows
    this._rows.forEach(cRow => {
      if (cRow) {
        // write the row to the stream
        this._writeRow(cRow);
      }
    });

    this._flushRows(true);

    if (!this.startedData) {
      this._writeOpenWorksheet();
      this._writeOpenSheetData();
    }
    this._writeCloseSheetData();
    // for some reason, Excel can't handle dimensions at the bottom of the file
    // this._writeDimensions();

    // the format fixes this order. Excel may refuse a file with another one
    this._writeSheetProtection();
    this._writeAutoFilter();
    this._writeMergeCells();
    this._writeConditionalFormatting();
    this._writeDataValidations();
    this._writeHyperlinks();
    this._writePageMargins();
    this._writePageSetup();
    this._writeHeaderFooter();
    this._writeRowBreaks();
    this._writeDrawing();
    // Legacy Data tag for comments
    this._writeLegacyData();
    this._writeBackground();
    this._writeExtensions();

    this._writeCloseWorksheet();
    // signal end of stream to workbook
    this.stream.end();

    if (this._commentsWriter) this._commentsWriter.commit();
    // also commit the hyperlinks if any
    this._sheetRelsWriter.commit();

    // we _cannot_ accept new rows from now on
    this.committed = true;
    this._openRows = null;
  }

  // return the current dimensions of the writer
  get dimensions() {
    return this._dimensions;
  }

  get views() {
    return this._views;
  }

  // no use after the first committed row
  set views(value) {
    this._views = value;
  }

  // =========================================================================
  // Columns

  // get the current columns array.
  get columns() {
    return this._columns;
  }

  // set the columns from an array of column definitions.
  // Note: any headers defined will overwrite existing values.
  set columns(value) {
    // calculate max header row count
    this._headerRowCount = value.reduce((pv, cv) => {
      const headerCount = (cv.header && 1) || (cv.headers && cv.headers.length) || 0;
      return Math.max(pv, headerCount);
    }, 0);

    // construct Column objects
    const columns = (this._columns = Column.createList(this));
    value.forEach(defn => {
      const column = new Column(this, columns.length + 1, false);
      columns.push(column);
      column.defn = defn;
    });
  }

  getColumnKey(key) {
    return this._keys[key];
  }

  setColumnKey(key, value) {
    this._keys[key] = value;
  }

  deleteColumnKey(key) {
    delete this._keys[key];
  }

  eachColumnKey(f) {
    _.each(this._keys, f);
  }

  // get a single column by col number. If it doesn't exist, it and any gaps before it
  // are created.
  getColumn(c) {
    if (typeof c === 'string') {
      // if it matches a key'd column, return that
      const col = this._keys[c];
      if (col) return col;

      // otherwise, assume letter
      c = colCache.l2n(c);
    }
    if (!this._columns) {
      this._columns = Column.createList(this);
    }
    if (c > this._columns.length) {
      let n = this._columns.length + 1;
      while (n <= c) {
        this._columns.push(new Column(this, n++));
      }
    }
    return this._columns[c - 1];
  }

  // =========================================================================
  // Rows

  // the rows that are not committed
  get _rows() {
    if (this.committed) throw new Error(`The worksheet "${this.name}" is committed, so it has no rows to change`);
    return this._openRows;
  }

  get _nextRow() {
    return this._rowZero + this._rows.length;
  }

  // iterate over every uncommitted row in the worksheet, including maybe empty rows
  eachRow(options, iteratee) {
    if (!iteratee) {
      iteratee = options;
      options = undefined;
    }
    if (options && options.includeEmpty) {
      const n = this._nextRow;
      for (let i = this._rowZero; i < n; i++) {
        iteratee(this.getRow(i), i);
      }
    } else {
      this._rows.forEach(row => {
        if (row.hasValues) {
          iteratee(row, row.number);
        }
      });
    }
  }

  // Gives false if the destination is slower than the rows, see WorkbookWriter.waitForDrain
  _commitRow(cRow) {
    // since rows must be written in order, we commit all rows up till and including cRow
    let found = false;
    const rows = this._rows;
    while (rows.length && !found) {
      const row = rows.shift();
      this._rowZero++;
      if (row) {
        this._writeRow(row);
        found = row.number === cRow.number;
        this._rowZero = row.number + 1;
      }
    }
    return !this._workbook.zip.isFull;
  }

  get lastRow() {
    // returns last uncommitted row
    if (this._rows.length) {
      return this._rows[this._rows.length - 1];
    }
    return undefined;
  }

  // find a row (if exists) by row number
  findRow(rowNumber) {
    const index = rowNumber - this._rowZero;
    return this._rows[index];
  }

  getRow(rowNumber) {
    const index = rowNumber - this._rowZero;

    // may fail if rows have been comitted
    if (index < 0) {
      throw new Error('Out of bounds: this row has been committed');
    }
    let row = this._rows[index];
    if (!row) {
      this._rows[index] = row = new Row(this, rowNumber);
    }
    return row;
  }

  addRow(value) {
    const row = new Row(this, this._nextRow);
    this._rows[row.number - this._rowZero] = row;
    row.values = value;
    return row;
  }

  addRows(values) {
    return values.map(value => this.addRow(value));
  }

  // ================================================================================
  // Cells

  // returns the cell at [r,c] or address given by r. If not found, return undefined
  findCell(r, c) {
    const address = colCache.getAddress(r, c);
    const row = this.findRow(address.row);
    return row ? row.findCell(address.col) : undefined;
  }

  // return the cell at [r,c] or address given by r. If not found, create a new one.
  getCell(r, c) {
    const address = colCache.getAddress(r, c);
    const row = this.getRow(address.row);
    return row.getCellEx(address);
  }

  mergeCells(...cells) {
    // may fail if rows have been comitted
    const dimensions = new Dimensions(cells);

    // check cells aren't already merged
    if (this._mergeIndex.find(dimensions)) {
      throw new Error('Cannot merge already merged cells');
    }

    // apply merge
    const master = this.getCell(dimensions.top, dimensions.left);
    for (let i = dimensions.top; i <= dimensions.bottom; i++) {
      for (let j = dimensions.left; j <= dimensions.right; j++) {
        if (i > dimensions.top || j > dimensions.left) {
          this.getCell(i, j).merge(master);
        }
      }
    }

    // index merge
    this._merges.push(dimensions);
    this._mergeIndex.add(dimensions);
  }

  // ===========================================================================
  // Conditional Formatting
  addConditionalFormatting(cf) {
    this.conditionalFormatting.push(cf);
  }

  removeConditionalFormatting(filter) {
    if (typeof filter === 'number') {
      this.conditionalFormatting.splice(filter, 1);
    } else if (filter instanceof Function) {
      this.conditionalFormatting = this.conditionalFormatting.filter(filter);
    } else {
      this.conditionalFormatting = [];
    }
  }

  // =========================================================================

  addBackgroundImage(imageId) {
    this._background = {
      imageId,
    };
  }

  getBackgroundImageId() {
    return this._background && this._background.imageId;
  }

  // =========================================================================
  // Charts

  // Add it before the rows that it is about: the file has their values only then, and some programs show
  // an empty chart without them. Excel reads the cells
  addChart(options, range) {
    this._checkOpen('addChart');
    const chart = new lazy.Chart(this, options, range);
    this._charts.push(chart);
    return chart;
  }

  getCharts() {
    return [...this._charts];
  }

  removeChart(chart) {
    this._checkOpen('removeChart');
    this._charts = this._charts.filter(own => own !== chart);
  }

  _checkOpen(name) {
    if (this.committed) throw new Error(`The worksheet "${this.name}" is committed: use ${name} before that`);
  }

  _watchChart(chart) {
    this._workbook._chartsWriter.watch(chart);
  }

  // =========================================================================
  // Notes

  get _sheetCommentsWriter() {
    if (!this._commentsWriter) {
      const options = {id: this.id, workbook: this._workbook};
      this._commentsWriter = new lazy.SheetCommentsWriter(this, this._sheetRelsWriter, options);
    }
    return this._commentsWriter;
  }

  // =========================================================================
  // Worksheet Protection
  protect(password, options) {
    // TODO: make this function truly async
    // perhaps marshal to worker thread or something
    return new Promise(resolve => {
      this.sheetProtection = {
        sheet: true,
      };
      if (options && 'spinCount' in options) {
        // force spinCount to be integer >= 0
        options.spinCount = Number.isFinite(options.spinCount) ? Math.round(Math.max(0, options.spinCount)) : 100000;
      }
      if (password) {
        this.sheetProtection.algorithmName = 'SHA-512';
        this.sheetProtection.saltValue = lazy.Encryptor.randomBytes(16).toString('base64');
        this.sheetProtection.spinCount = options && 'spinCount' in options ? options.spinCount : 100000; // allow user specified spinCount
        this.sheetProtection.hashValue = lazy.Encryptor.convertPasswordToHash(
          password,
          'SHA512',
          this.sheetProtection.saltValue,
          this.sheetProtection.spinCount
        );
      }
      if (options) {
        this.sheetProtection = Object.assign(this.sheetProtection, options);
        if (!password && 'spinCount' in options) {
          delete this.sheetProtection.spinCount;
        }
      }
      resolve();
    });
  }

  unprotect() {
    this.sheetProtection = null;
  }

  // ================================================================================

  _write(text) {
    this.stream.write(text);
  }

  _writeSheetProperties(properties, pageSetup) {
    const sheetPropertiesModel = {
      outlineProperties: properties && properties.outlineProperties,
      tabColor: properties && properties.tabColor,
      pageSetup:
        pageSetup && pageSetup.fitToPage
          ? {
              fitToPage: pageSetup.fitToPage,
            }
          : undefined,
    };

    this._write(xform.sheetProperties.toXml(sheetPropertiesModel));
  }

  _writeSheetFormatProperties(properties) {
    const sheetFormatPropertiesModel = properties
      ? {
          defaultRowHeight: properties.defaultRowHeight,
          autoRowHeight: properties.autoRowHeight,
          dyDescent: properties.dyDescent,
          outlineLevelCol: properties.outlineLevelCol,
          outlineLevelRow: properties.outlineLevelRow,
        }
      : undefined;
    if (properties.defaultColWidth || properties.defaultColWidth === 0) {
      sheetFormatPropertiesModel.defaultColWidth = properties.defaultColWidth;
    }

    this._write(xform.sheetFormatProperties.toXml(sheetFormatPropertiesModel));
  }

  _writeOpenWorksheet() {
    this._write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    this._write(
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
        ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
        ' mc:Ignorable="x14ac"' +
        ' xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">'
    );

    this._writeSheetProperties(this.properties, this.pageSetup);

    this._write(xform.sheetViews.toXml(this.views || []));

    this._writeSheetFormatProperties(this.properties);
  }

  _writeColumns() {
    const cols = Column.toModel(this.columns);
    if (cols) {
      xform.columns.prepare(cols, {styles: this._workbook.styles});
      this.stream.write(xform.columns.toXml(cols));
    }
  }

  _writeOpenSheetData() {
    this._write('<sheetData>');
  }

  _writeRow(row) {
    if (!this.startedData) {
      this._writeOpenWorksheet();
      this._writeColumns();
      this._writeOpenSheetData();
      this.startedData = true;
    }

    if (this._chartAreas) this._chartAreas.forEach(values => values.add(row, row.number, this._columns));

    // eslint-disable-next-line no-underscore-dangle
    if (row.hasValues || row._isKept || row._hasNotes) {
      this._sendLater();
      if (this.stream.takesRows) {
        this._packRow(row);
        return;
      }
      const {model} = row;
      const options = {
        sheetNames: this._workbook._sheetNames,
        written: this._workbook._writtenNames,
        styles: this._workbook.styles,
        sharedStrings: this.useSharedStrings ? this._workbook.sharedStrings : undefined,
        hyperlinks: this._sheetRelsWriter.hyperlinksProxy,
        merges: this._merges,
        formulae: this._formulae,
        siFormulae: this._siFormulae,
        filled: this._filled,
        date1904: this._workbook._date1904,
        comments: [],
        isStream: true,
      };
      xform.row.prepare(model, options);
      this._siFormulae = options.siFormulae;
      this._filled = options.filled;
      this.stream.write(xform.row.toXml(model));

      if (options.comments.length) {
        this.hasComments = true;
        this._sheetCommentsWriter.addComments(options.comments, row);
      }
    }
  }

  // The same with an engine: the row goes to packed columns
  _packRow(row) {
    if (!this._packer) {
      const options = {
        hyperlinks: this._sheetRelsWriter.hyperlinksProxy,
        merges: this._merges,
        formulae: this._formulae,
        written: this._workbook._writtenNames,
        date1904: this._workbook._date1904,
      };
      // eslint-disable-next-line no-underscore-dangle
      this._packer = new SheetPacker(this, options, this._workbook._styleIds, true);
      this._startRows(FIRST_CELLS);
    }
    const packer = this._packer;
    if (!packer.hasRoom(row)) {
      this._flushRows(false);
      this._startRows(Math.min(this._room * 2, CELLS), row.cellCount);
      this._sendLater();
    }

    const {options} = packer;
    options.sharedStrings = this.useSharedStrings ? this._workbook.sharedStrings : undefined;
    options.siFormulae = this._siFormulae;
    options.sheetNames = this._workbook._sheetNames;
    options.comments = [];
    try {
      packer.add(row);
      if (options.filled) packer.fill(row);
    } catch (error) {
      packer.undo();
      throw error;
    }
    this._siFormulae = options.siFormulae;

    if (options.comments.length) {
      this.hasComments = true;
      this._sheetCommentsWriter.addComments(options.comments, row);
    }
  }

  // room for more rows, and for one of `cells`
  _startRows(room, cells = 0) {
    this._room = room;
    const {_packer: packer} = this;
    packer.start(packer.rowsFor(room), Math.max(room, cells));
  }

  // The packer must start again after this
  _flushRows(isLast) {
    // before the first row there is nothing to stop
    if (this.startedData) this.stream.sendNoMore();
    if (this._packer && !this._packer.isEmpty) this.stream.writeRows(this._packer.take(), isLast);
  }

  // Rows that come slowly must not wait until there are many of them
  _sendLater() {
    if (!this.stream.isSending) this._sendSoon();
  }

  // not in `_sendLater`, that each row calls: see `values` in ../../doc/row.js
  _sendSoon() {
    this.stream.sendLater(() => {
      if (this._packer) this._sendRows();
      else this.stream.flush();
    });
  }

  _sendRows() {
    this._flushRows(false);
    this._startRows(FIRST_CELLS);
  }

  _writeCloseSheetData() {
    this._write('</sheetData>');
  }

  _writeMergeCells() {
    if (this._merges.length) {
      this._write(`<mergeCells count="${this._merges.length}">`);
      this._merges.forEach(merge => {
        this._write(`<mergeCell ref="${merge}"/>`);
      });
      this._write('</mergeCells>');
    }
  }

  _writeHyperlinks() {
    // eslint-disable-next-line no-underscore-dangle
    const {_hyperlinks: hyperlinks} = this._sheetRelsWriter;
    const {_writtenNames: written} = this._workbook;
    if (written) hyperlinks.forEach(({target}) => written.addLink(target));
    this.stream.write(xform.hyperlinks.toXml(hyperlinks));
  }

  _writeConditionalFormatting() {
    const options = {
      styles: this._workbook.styles,
    };
    const {_sheetNames: names, _writtenNames: written} = this._workbook;
    const conditionalFormattings = names ? names.rules(this.conditionalFormatting) : this.conditionalFormatting;
    this._formattings = conditionalFormattings;
    if (!conditionalFormattings.length) return;
    if (written) conditionalFormattings.forEach(({rules}) => written.addRules(rules || []));
    xform.conditionalFormattings.prepare(conditionalFormattings, options);
    // some rules have a part in the extensions, or are only there
    xform.extLst.prepare({conditionalFormattings}, options);
    this.stream.write(xform.conditionalFormattings.toXml(conditionalFormattings));
  }

  _writeExtensions() {
    if (!this._formattings.length) return;
    this.stream.write(xform.extLst.toXml({conditionalFormattings: this._formattings}));
  }

  _writeRowBreaks() {
    this.stream.write(xform.rowBreaks.toXml(this.rowBreaks));
  }

  _writeDataValidations() {
    const {_sheetNames: names, _writtenNames: written, _date1904: date1904} = this._workbook;
    const {model} = this.dataValidations;
    if (!model || !Object.keys(model).length) return;
    const validations = names ? names.validations(model) : model;
    if (written) written.addRules(Object.values(validations));
    this.stream.write(xform.dataValidations.toXml(validations, date1904));
  }

  _writeSheetProtection() {
    this.stream.write(xform.sheetProtection.toXml(this.sheetProtection));
  }

  _writePageMargins() {
    this.stream.write(xform.pageMargins.toXml(this.pageSetup.margins));
  }

  _writePageSetup() {
    this.stream.write(xform.pageSeteup.toXml(this.pageSetup));
  }

  _writeHeaderFooter() {
    this.stream.write(xform.headerFooter.toXml(this.headerFooter));
  }

  _writeAutoFilter() {
    this.stream.write(xform.autoFilter.toXml(this.autoFilter));
  }

  _writeBackground() {
    if (this._background) {
      if (this._background.imageId !== undefined) {
        const image = this._workbook.getImage(this._background.imageId);
        const pictureId = this._sheetRelsWriter.addMedia({
          Target: `../media/${image.name}`,
          Type: RelType.Image,
        });

        this._background = {
          ...this._background,
          rId: pictureId,
        };
      }
      this.stream.write(xform.picture.toXml({rId: this._background.rId}));
    }
  }

  _writeDrawing() {
    if (!this._charts.length) return;
    const Target = this._workbook._chartsWriter.addDrawing(this);
    const rId = this._sheetRelsWriter.addRelationship({Type: RelType.Drawing, Target});
    this._write(`<drawing r:id="${rId}"/>`);
  }

  _writeLegacyData() {
    if (this.hasComments) {
      this._write(`<legacyDrawing r:id="${this._sheetCommentsWriter.vmlRelId}"/>`);
    }
  }

  _writeDimensions() {
    // for some reason, Excel can't handle dimensions at the bottom of the file
    // and we don't know the dimensions until the commit, so don't write them.
    // this._write('<dimension ref="' + this._dimensions + '"/>');
  }

  _writeCloseWorksheet() {
    this._write('</worksheet>');
  }
}

module.exports = WorksheetWriter;
