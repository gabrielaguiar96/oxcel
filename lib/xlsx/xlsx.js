const lazy = require('../utils/lazy')({
  Plan: () => require('./plan'),
  Reader: () => require('./reader'),
  StreamBuf: () => require('../utils/stream-buf'),
  Writer: () => require('./writer'),
});

class XLSX {
  constructor(workbook) {
    this.workbook = workbook;
  }

  async writeBuffer(options) {
    // a user may have another `write`
    if (this.write === XLSX.prototype.write) {
      if (options && options.format !== undefined && lazy.Plan.isOds(options)) {
        return this._startOds(options).generate();
      }
      const {zip, model} = this._startZip(options || {});
      await this._addParts(zip, model);
      return zip.generate();
    }
    const stream = new lazy.StreamBuf();
    await this.write(stream, options);
    return stream.read();
  }
}

// What reads a file and what makes one are in files of their own: a program that only does one of these loads nothing
// of the other
const take = (load, names) =>
  names.forEach(name => {
    const value = function(...args) {
      return load()[name].apply(this, args);
    };
    Object.defineProperty(XLSX.prototype, name, {value, configurable: true, writable: true});
  });

take(() => lazy.Reader, [
  'readFile',
  'parseRels',
  'parseWorkbook',
  'parseSharedStrings',
  'reconcile',
  '_processWorksheetEntry',
  '_processCommentEntry',
  '_processTableEntry',
  '_processWorksheetRelsEntry',
  '_processMediaEntry',
  '_processDrawingEntry',
  '_processDrawingRelsEntry',
  '_feed',
  '_readTwice',
  '_keepText',
  '_processVmlDrawingEntry',
  '_processOtherParts',
  '_processThemeEntry',
  'createInputStream',
  'read',
  'load',
  '_loadEncrypted',
  '_loadZip',
  '_takeBytes',
  '_lookAtTheme',
  '_addMedium',
  '_parsePart',
  '_entryStream',
  '_processEntry',
  '_checkParts',
  '_dropLinks',
  '_sheetsOfParts',
  '_findSheetsOfParts',
  '_loadEntries',
  '_loadParts',
]);

take(() => lazy.Writer, [
  'addMedia',
  '_warnOfPicture',
  'addDrawings',
  'addCharts',
  'addTables',
  'addMetadata',
  'addPreserved',
  'addPivotTables',
  'addContentTypes',
  'addApp',
  'addCore',
  'addThemes',
  'addOfficeRels',
  'addWorkbookRels',
  'addSharedStrings',
  'addStyles',
  'addWorkbook',
  'addWorksheets',
  '_finalize',
  '_makeCharts',
  'prepareModel',
  'write',
  '_addParts',
  '_startOds',
  '_startZip',
  '_takeContent',
  'writeFile',
]);

XLSX.RelType = require('./rel-type');

module.exports = XLSX;
