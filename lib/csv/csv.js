const fs = require('fs');
const {Readable} = require('stream');
const {dateWriter, datesReader} = require('./dates');
const lazy = require('../utils/lazy')({
  Output: () => require('./output'),
  Reader: () => require('./reader'),
});

const {
  fs: {exists},
} = require('../utils/utils');

/* eslint-disable quote-props */
const SpecialValues = {
  true: true,
  false: false,
  '#N/A': {error: '#N/A'},
  '#REF!': {error: '#REF!'},
  '#NAME?': {error: '#NAME?'},
  '#DIV/0!': {error: '#DIV/0!'},
  '#NULL!': {error: '#NULL!'},
  '#VALUE!': {error: '#VALUE!'},
  '#NUM!': {error: '#NUM!'},
};
/* eslint-ensable quote-props */

class CSV {
  constructor(workbook) {
    this.workbook = workbook;
    this.worksheet = null;
  }

  async readFile(filename, options) {
    options = options || {};
    if (!(await exists(filename))) {
      throw new Error(`File not found: ${filename}`);
    }
    const stream = fs.createReadStream(filename);
    try {
      return await new Promise((resolve, reject) => {
        // this stream is ours, and nobody else can see its error
        stream.on('error', reject);
        this.read(stream, options).then(resolve, reject);
      });
    } finally {
      stream.close();
    }
  }

  read(stream, options) {
    options = options || {};

    return new Promise((resolve, reject) => {
      const worksheet = this.workbook.addWorksheet(options.sheetName);

      const readDate = datesReader(
        options.dateFormats || ['YYYY-MM-DD[T]HH:mm:ssZ', 'YYYY-MM-DD[T]HH:mm:ss', 'MM-DD-YYYY', 'YYYY-MM-DD']
      );
      const map =
        options.map ||
        function(datum) {
          if (datum === '') {
            return null;
          }
          // for Number it is 0
          if (/^\s+$/.test(datum)) {
            return datum;
          }
          const datumNumber = Number(datum);
          if (!Number.isNaN(datumNumber) && datumNumber !== Infinity) {
            return datumNumber;
          }
          const date = readDate(datum);
          if (date) {
            return date;
          }
          return Object.prototype.hasOwnProperty.call(SpecialValues, datum) ? SpecialValues[datum] : datum;
        };

      // a column without a name is not in the data
      let indexes = null;
      const reader = new lazy.Reader(options.parserOptions, {
        onHeaders(names) {
          const columns = names.map((name, index) => ({name, index})).filter(({name}) => name !== undefined);
          indexes = columns.map(({index}) => index);
          worksheet.columns = columns.map(({name}) => ({header: name, key: name}));
        },
        onRow(row) {
          worksheet.addRow(indexes ? indexes.map(index => map(row[index], index)) : row.map(map));
        },
      });
      reader.on('finish', () => resolve(worksheet)).on('error', reject);

      stream.pipe(reader);
    });
  }

  /**
   * @deprecated since version 4.0. You should use `CSV#read` instead. Please follow upgrade instruction: https://github.com/exceljs/exceljs/blob/master/UPGRADE-4.0.md
   */
  createInputStream() {
    throw new Error(
      '`CSV#createInputStream` is deprecated. You should use `CSV#read` instead. This method will be removed in version 5.0. Please follow upgrade instruction: https://github.com/exceljs/exceljs/blob/master/UPGRADE-4.0.md'
    );
  }

  // The text of the worksheet that the options say
  _output(options) {
    // const separator = options.separator || ',';
    // const quoteChar = options.quoteChar || '\'';

    const worksheet = this.workbook.getWorksheet(options.sheetName || options.sheetId);
    const output = new lazy.Output(options);

    const {dateFormat, dateUTC} = options;
    let writeDate;
    const map =
      options.map ||
      (value => {
        // most are a text or a number, and none of the fields below is in one
        if (value && typeof value === 'object') {
          if (value.text || value.hyperlink) {
            return value.hyperlink || value.text || '';
          }
          if (value.formula || value.sharedFormula || value.shareType || value.result) {
            const {result} = value;
            return result === undefined || result === null || Number.isNaN(result) ? '' : result;
          }
          if (value instanceof Date) {
            if (!writeDate) {
              writeDate = dateWriter(dateFormat || (dateUTC ? 'YYYY-MM-DDTHH:mm:ss[Z]' : 'YYYY-MM-DDTHH:mm:ssZ'), dateUTC);
            }
            return writeDate(value);
          }
          if (value.error) {
            return value.error;
          }
          return JSON.stringify(value);
        }
        return value;
      });

    const includeEmptyRows = options.includeEmptyRows === undefined || options.includeEmptyRows;
    let lastRow = 1;
    if (worksheet) {
      worksheet.eachRow((row, rowNumber) => {
        if (includeEmptyRows) {
          while (lastRow++ < rowNumber - 1) {
            output.add([]);
          }
        }
        const {values} = row;
        values.shift();
        output.add(values.map(map));
        lastRow = rowNumber;
      });
    }
    output.end();
    return output;
  }

  write(stream, options) {
    return new Promise((resolve, reject) => {
      const output = this._output(options || {});
      const source = new Readable({
        read() {
          output.next((error, bytes) => {
            if (error) this.destroy(error);
            else this.push(bytes);
          });
        },
      });
      stream.on('finish', () => {
        resolve();
      });
      source.on('error', reject);
      source.pipe(stream);
    });
  }

  async writeFile(filename, options) {
    options = options || {};

    const streamOptions = {
      encoding: options.encoding || 'utf8',
    };
    const stream = fs.createWriteStream(filename, streamOptions);
    try {
      await new Promise((resolve, reject) => {
        // this stream is ours, and nobody else can see its error
        stream.on('error', reject);
        this.write(stream, options).then(resolve, reject);
      });
    } catch (error) {
      stream.destroy();
      throw error;
    }
  }

  async writeBuffer(options) {
    const output = this._output(options || {});
    const all = [];
    const next = () =>
      new Promise((resolve, reject) => output.next((error, bytes) => (error ? reject(error) : resolve(bytes))));
    // eslint-disable-next-line no-await-in-loop
    for (let bytes = await next(); bytes; bytes = await next()) all.push(bytes);
    return Buffer.concat(all);
  }
}

module.exports = CSV;
