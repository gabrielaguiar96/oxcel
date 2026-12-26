const fs = require('fs');
const fastCsv = require('fast-csv');
const customParseFormat = require('dayjs/plugin/customParseFormat');
const utc = require('dayjs/plugin/utc');
const dayjs = require('dayjs').extend(customParseFormat).extend(utc);
const {Transform} = require('readable-stream');
const StreamBuf = require('../utils/stream-buf');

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

const DIGITS = ['YYYY', 'YY', 'M', 'MM', 'D', 'DD', 'H', 'HH', 'h', 'hh', 'm', 'mm', 's', 'ss', 'SSS'];

// A quick test for a format: a text that fails it cannot be a date, and most texts are not. Dayjs
// takes long to say so. If the format has something else than digits and signs (names of months,
// for example), all the texts pass
const mayBeDate = format => {
  let isKnown = typeof format === 'string';
  const source = String(format).replace(/\[([^\]]*)]|([a-z])\2*|[^]/gi, (part, literal) => {
    if (DIGITS.includes(part)) return '-?\\d{1,4}';
    if (part === 'Z' || part === 'ZZ') return '[-+]\\d{1,4}:?\\d{0,2}';
    if (literal === undefined && /[a-z]/i.test(part)) isKnown = false;
    return (literal === undefined ? part : literal).replace(/[\\^$.*+?()[\]{}|/-]/g, '\\$&');
  });
  const regex = isKnown && new RegExp(`^${source}$`);
  return text => !regex || regex.test(text);
};

// The formatter gives UTF-8. These are the others that Node can write
const OTHER_ENCODINGS = /^(latin1|binary|ascii|ucs-?2|utf-?16le)$/i;

const encoder = encoding =>
  new Transform({
    transform(chunk, _, callback) {
      callback(null, Buffer.from(chunk.toString(), encoding));
    },
  });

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
    const worksheet = await this.read(stream, options);
    stream.close();
    return worksheet;
  }

  read(stream, options) {
    options = options || {};

    return new Promise((resolve, reject) => {
      const worksheet = this.workbook.addWorksheet(options.sheetName);

      const dateFormats = (options.dateFormats || [
        'YYYY-MM-DD[T]HH:mm:ssZ',
        'YYYY-MM-DD[T]HH:mm:ss',
        'MM-DD-YYYY',
        'YYYY-MM-DD',
      ]).map(format => ({format, mayBe: mayBeDate(format)}));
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
          const dt = dateFormats.reduce((matchingDate, {format, mayBe}) => {
            if (matchingDate || !mayBe(datum)) {
              return matchingDate;
            }
            const dayjsObj = dayjs(datum, format, true);
            if (dayjsObj.isValid()) {
              return dayjsObj;
            }
            return null;
          }, null);
          if (dt) {
            return new Date(dt.valueOf());
          }
          return Object.prototype.hasOwnProperty.call(SpecialValues, datum) ? SpecialValues[datum] : datum;
        };

      let headers = null;
      const csvStream = fastCsv
        .parse(options.parserOptions)
        .on('headers', names => {
          // a column without a name is not in the data
          headers = names.map((name, index) => ({name, index})).filter(({name}) => name !== undefined);
          worksheet.columns = headers.map(({name}) => ({header: name, key: name}));
        })
        .on('data', data => {
          worksheet.addRow(headers ? headers.map(({name, index}) => map(data[name], index)) : data.map(map));
        })
        .on('end', () => {
          csvStream.emit('worksheet', worksheet);
        });

      csvStream.on('worksheet', resolve).on('error', reject);

      stream.pipe(csvStream);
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

  write(stream, options) {
    return new Promise((resolve, reject) => {
      options = options || {};
      // const separator = options.separator || ',';
      // const quoteChar = options.quoteChar || '\'';

      const worksheet = this.workbook.getWorksheet(options.sheetName || options.sheetId);

      const csvStream = fastCsv.format(options.formatterOptions);
      stream.on('finish', () => {
        resolve();
      });
      csvStream.on('error', reject);
      const {encoding} = options;
      (OTHER_ENCODINGS.test(encoding) ? csvStream.pipe(encoder(encoding)) : csvStream).pipe(stream);

      const {dateFormat, dateUTC} = options;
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
              if (dateFormat) {
                return dateUTC
                  ? dayjs.utc(value).format(dateFormat)
                  : dayjs(value).format(dateFormat);
              }
              return dateUTC ? dayjs.utc(value).format() : dayjs(value).format();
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
              csvStream.write([]);
            }
          }
          const {values} = row;
          values.shift();
          csvStream.write(values.map(map));
          lastRow = rowNumber;
        });
      }
      csvStream.end();
    });
  }

  writeFile(filename, options) {
    options = options || {};

    const streamOptions = {
      encoding: options.encoding || 'utf8',
    };
    const stream = fs.createWriteStream(filename, streamOptions);

    return this.write(stream, options);
  }

  async writeBuffer(options) {
    const stream = new StreamBuf();
    await this.write(stream, options);
    return stream.read();
  }
}

module.exports = CSV;
