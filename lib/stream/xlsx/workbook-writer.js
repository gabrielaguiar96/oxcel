const fs = require('fs');

const lazy = require('../../utils/lazy')({
  DefinedNames: () => require('../../doc/defined-names'),
  StreamBuf: () => require('../../utils/stream-buf'),
  FormerNames: () => require('../../doc/former-names').FormerNames,
  Warnings: () => require('../../xlsx/keep/warnings').Warnings,
  SharedStringsXform: () => require('../../xlsx/xform/strings/shared-strings-xform'),
  ChartsWriter: () => require('./charts-writer'),
});
const ZipOutput = require('../zip-output');

const RelType = require('../../xlsx/rel-type');
const StylesXform = require('../../xlsx/xform/style/styles-xform');
const SharedStrings = require('../../utils/shared-strings');

const CoreXform = require('../../xlsx/xform/core/core-xform');
const RelationshipsXform = require('../../xlsx/xform/core/relationships-xform');
const ContentTypesXform = require('../../xlsx/xform/core/content-types-xform');
const AppXform = require('../../xlsx/xform/core/app-xform');
const WorkbookXform = require('../../xlsx/xform/book/workbook-xform');
const SharedStringXform = require('../../xlsx/xform/strings/shared-string-xform');
const {StyleIds} = require('../../xlsx/fast-write');

const WorksheetWriter = require('./worksheet-writer');
const WrittenNames = require('./written-names');

const theme1Xml = require('../../xlsx/xml/theme1');

class WorkbookWriter {
  constructor(options) {
    options = options || {};
    // nobody should think that the file has one
    if (options.password !== undefined) throw new Error('A stream cannot write a file with a password. Use workbook.xlsx');

    this.created = options.created || new Date();
    this.modified = options.modified || this.created;
    this.creator = options.creator || 'ExcelJS';
    this.lastModifiedBy = options.lastModifiedBy || 'ExcelJS';
    this.lastPrinted = options.lastPrinted;

    // using shared strings creates a smaller xlsx file but may use more memory
    this.useSharedStrings = options.useSharedStrings || false;
    this.controlCharacters = options.controlCharacters || false;
    // for good: the rows that are written have it
    Object.defineProperty(this, '_date1904', {value: !!options.date1904});
    this.sharedStrings = new SharedStrings();

    // style manager
    this.styles = options.useStyles ? new StylesXform(true) : new StylesXform.Mock(true);
    this.defaultFont = options.defaultFont;
    this.styles.useFile(this);
    this._styleIds = new StyleIds(this.styles);

    // the DefinedNames, when somebody asks for them
    this._names = undefined;
    this._writtenNames = new WrittenNames();

    this._worksheets = [];
    // what is not as it was in the formulas, in the form of `Workbook.warnings`. All of it is there after `commit`
    this.warnings = [];
    this.views = [];
    this.calcProperties = {};

    this.zipOptions = options.zip;

    this.media = [];
    this.commentRefs = [];
    // the first chart makes it
    this._charts = undefined;

    this.zip = new ZipOutput(this.zipOptions);
    if (options.stream) {
      this.stream = options.stream;
    } else if (options.filename) {
      this.stream = fs.createWriteStream(options.filename);
    } else {
      this.stream = new lazy.StreamBuf();
    }
    this._failure = null; // why there will be no file
    this._isDone = false;
    this._onEnd = null;
    // An error can come long before the commit, and it is the commit that says so. A destination
    // that somebody closes, as a browser that stops a download, gives no error at all
    const fail = error => this._fail(error);
    this.stream.on('error', fail);
    this.stream.on('close', () => fail(new Error('The output closed before the workbook was complete')));
    this.zip.on('error', fail);
    this.zip.pipe(this.stream);

    // these bits can be added right now
    this.promise = Promise.all([this.addThemes(), this.addOfficeRels()]);
  }

  get definedNames() {
    if (!this._names) this._names = new lazy.DefinedNames(this);
    return this._names;
  }

  _openStream(path) {
    const stream = this.zip.open(path);
    stream.on('finish', () => {
      stream.emit('zipped');
    });
    return stream;
  }

  _fail(error) {
    if (this._failure || this._isDone) return;
    this._failure = error;
    // what waits is of no use now
    this.zip.destroy();
    if (this._onEnd) this._onEnd();
  }

  // When `commit()` of a row gives false, more rows only wait in memory. This waits until the
  // destination took enough of them
  async waitForDrain() {
    await this.zip.waitForDrain();
    if (this._failure) throw this._failure;
  }

  _commitWorksheets() {
    const commitWorksheet = function(worksheet) {
      if (!worksheet.committed) {
        return new Promise(resolve => {
          worksheet.stream.on('zipped', () => {
            resolve();
          });
          worksheet.commit();
        });
      }
      return Promise.resolve();
    };
    // if there are any uncommitted worksheets, commit them now and wait
    const promises = this._worksheets.map(commitWorksheet);
    if (promises.length) {
      return Promise.all(promises);
    }
    return Promise.resolve();
  }

  async commit() {
    if (this._failure) throw this._failure;
    // commit all worksheets, then add suplimentary files
    await this.promise;
    await this.addMedia();
    await this._commitWorksheets();
    this._addCharts();
    await Promise.all([
      this.addContentTypes(),
      this.addApp(),
      this.addCore(),
      this.addSharedStrings(),
      this.addStyles(),
      this.addWorkbookRels(),
    ]);
    await this.addWorkbook();
    return this._finalize();
  }

  get nextId() {
    // find the next unique spot to add worksheet
    let i;
    for (i = 1; i < this._worksheets.length; i++) {
      if (!this._worksheets[i]) {
        return i;
      }
    }
    return this._worksheets.length || 1;
  }

  addImage(image) {
    const id = this.media.length;
    const medium = Object.assign({}, image, {type: 'image', name: `image${id}.${image.extension}`});
    this.media.push(medium);
    return id;
  }

  getImage(id) {
    return this.media[id];
  }

  addChartsheet() {
    throw new Error('A WorkbookWriter has no chart sheets. Use a Workbook, or put the chart in a worksheet with addChart');
  }

  addWorksheet(name, options) {
    // it's possible to add a worksheet with different than default
    // shared string handling
    // in fact, it's even possible to switch it mid-sheet
    options = options || {};
    const useSharedStrings =
      options.useSharedStrings !== undefined ? options.useSharedStrings : this.useSharedStrings;

    if (options.tabColor) {
      // eslint-disable-next-line no-console
      console.trace('tabColor option has moved to { properties: tabColor: {...} }');
      options.properties = Object.assign(
        {
          tabColor: options.tabColor,
        },
        options.properties
      );
    }

    const id = this.nextId;
    name = name || `sheet${id}`;

    const worksheet = new WorksheetWriter({
      id,
      name,
      workbook: this,
      useSharedStrings,
      properties: options.properties,
      state: options.state,
      pageSetup: options.pageSetup,
      views: options.views,
      autoFilter: options.autoFilter,
      headerFooter: options.headerFooter,
    });

    this._worksheets[id] = worksheet;
    if (this._formerNames) this._formerNames.start(worksheet);
    if (this._charts) this._charts.settle();
    return worksheet;
  }

  // A sheet can get another name until the end. The names of the workbook, and the rows after that, follow it
  _rememberName(name, sheet) {
    if (!this._formerNames) this._formerNames = new lazy.FormerNames(this);
    this._formerNames.add(name, sheet);
    // the formulas that wait are known when their rows go
    this._worksheets.forEach(own => own && own._packer && !own.committed && own._sendRows());
    this._writtenNames.rename(name, sheet);
  }

  get _sheetNames() {
    return this._formerNames && this._formerNames.names;
  }

  getWorksheet(id) {
    if (id === undefined) {
      return this._worksheets.find(() => true);
    }
    if (typeof id === 'number') {
      return this._worksheets[id];
    }
    if (typeof id === 'string') {
      return this._worksheets.find(worksheet => worksheet && worksheet.name === id);
    }
    return undefined;
  }

  get _chartsWriter() {
    if (!this._charts) this._charts = new lazy.ChartsWriter(this);
    return this._charts;
  }

  _addCharts() {
    if (!this._charts) return;
    try {
      this._chartsWriter.write(this.zip);
    } catch (error) {
      // as when a chart is about a sheet that never came
      this._fail(error);
      throw error;
    }
  }

  addStyles() {
    return new Promise(resolve => {
      this.zip.append(this.styles.xml, {name: 'xl/styles.xml'});
      resolve();
    });
  }

  addThemes() {
    return new Promise(resolve => {
      this.zip.append(theme1Xml, {name: 'xl/theme/theme1.xml'});
      resolve();
    });
  }

  addOfficeRels() {
    return new Promise(resolve => {
      const xform = new RelationshipsXform();
      const xml = xform.toXml([
        {Id: 'rId1', Type: RelType.OfficeDocument, Target: 'xl/workbook.xml'},
        {Id: 'rId2', Type: RelType.CoreProperties, Target: 'docProps/core.xml'},
        {Id: 'rId3', Type: RelType.ExtenderProperties, Target: 'docProps/app.xml'},
      ]);
      this.zip.append(xml, {name: '/_rels/.rels'});
      resolve();
    });
  }

  addContentTypes() {
    return new Promise(resolve => {
      const model = {
        worksheets: this._worksheets.filter(Boolean),
        sharedStrings: this.sharedStrings,
        commentRefs: this.commentRefs,
        media: this.media,
        drawings: this._charts ? this._charts.drawings : [],
        charts: this._charts ? this._charts.charts : [],
      };
      const xform = new ContentTypesXform();
      const xml = xform.toXml(model);
      this.zip.append(xml, {name: '[Content_Types].xml'});
      resolve();
    });
  }

  addMedia() {
    return Promise.all(
      this.media.map(medium => {
        if (medium.type === 'image') {
          const filename = `xl/media/${medium.name}`;
          if (medium.filename) {
            return this.zip.file(medium.filename, {name: filename});
          }
          if (medium.buffer) {
            return this.zip.append(medium.buffer, {name: filename});
          }
          if (medium.base64) {
            const dataimg64 = medium.base64;
            const content = dataimg64.substring(dataimg64.indexOf(',') + 1);
            return this.zip.append(content, {name: filename});
          }
        }
        throw new Error('Unsupported media');
      })
    );
  }

  addApp() {
    return new Promise(resolve => {
      const model = {
        worksheets: this._worksheets.filter(Boolean),
      };
      const xform = new AppXform();
      const xml = xform.toXml(model);
      this.zip.append(xml, {name: 'docProps/app.xml'});
      resolve();
    });
  }

  addCore() {
    return new Promise(resolve => {
      const coreXform = new CoreXform();
      const xml = coreXform.toXml(this);
      this.zip.append(xml, {name: 'docProps/core.xml'});
      resolve();
    });
  }

  addSharedStrings() {
    if (this.sharedStrings.count) {
      return new Promise(resolve => {
        const name = '/xl/sharedStrings.xml';
        if (this.zip.takesStrings) {
          this.zip.append({strings: this._packStrings()}, {name});
        } else {
          const sharedStringsXform = new lazy.SharedStringsXform();
          if (this.controlCharacters) {
            const {phoneticsWith} = require('../../xlsx/control-characters');
            sharedStringsXform.phonetics = phoneticsWith();
          }
          this.zip.append(sharedStringsXform.toXml(this.sharedStrings), {name});
        }
        resolve();
      });
    }
    return Promise.resolve();
  }

  // what an engine wants to know about the strings
  _packStrings() {
    const {values} = this.sharedStrings;
    const xform = new SharedStringXform();
    const rich = new Map();
    const {stringXml} = this.controlCharacters ? require('../../xlsx/control-characters') : {};
    const list = values.map((value, i) => {
      const xml = stringXml && stringXml(value);
      if (typeof value === 'string' && !xml) return value;
      rich.set(i, xml || xform.toXml(value));
      return null;
    });
    return {count: values.length, list, rich};
  }

  addWorkbookRels() {
    let count = 1;
    const relationships = [
      {Id: `rId${count++}`, Type: RelType.Styles, Target: 'styles.xml'},
      {Id: `rId${count++}`, Type: RelType.Theme, Target: 'theme/theme1.xml'},
    ];
    if (this.sharedStrings.count) {
      relationships.push({
        Id: `rId${count++}`,
        Type: RelType.SharedStrings,
        Target: 'sharedStrings.xml',
      });
    }
    this._worksheets.forEach(worksheet => {
      if (worksheet) {
        worksheet.rId = `rId${count++}`;
        relationships.push({
          Id: worksheet.rId,
          Type: RelType.Worksheet,
          Target: `worksheets/sheet${worksheet.id}.xml`,
        });
      }
    });
    return new Promise(resolve => {
      const xform = new RelationshipsXform();
      const xml = xform.toXml(relationships);
      this.zip.append(xml, {name: '/xl/_rels/workbook.xml.rels'});
      resolve();
    });
  }

  addWorkbook() {
    const {zip} = this;
    const model = {
      worksheets: this._worksheets.filter(Boolean),
      definedNames: this._names ? this._names.model : [],
      views: this.views,
      properties: {date1904: this._date1904},
      calcProperties: this.calcProperties || {},
    };
    const names = this._sheetNames;
    if (names) model.definedNames = model.definedNames.map(name => names.definedName(name));
    if (names && names.count.unsure) {
      new lazy.Warnings(this.warnings).add('formulas.names', undefined, names.count.unsure);
    }
    this._writtenNames.renamed.forEach(({name}) => new lazy.Warnings(this.warnings).add('formulas.written', name));

    return new Promise(resolve => {
      const xform = new WorkbookXform();
      xform.prepare(model);
      zip.append(xform.toXml(model), {name: '/xl/workbook.xml'});
      resolve();
    });
  }

  _finalize() {
    return new Promise((resolve, reject) => {
      this._onEnd = () => {
        if (this._failure) reject(this._failure);
        else resolve(this);
      };
      this.stream.on('finish', () => {
        this._isDone = true;
        this._onEnd();
      });
      // no event comes from one that was closed before this got it
      if (this.stream.destroyed) this._fail(new Error('The output was closed'));
      if (this._failure) this._onEnd();
      else this.zip.finalize();
    });
  }
}

module.exports = WorkbookWriter;
