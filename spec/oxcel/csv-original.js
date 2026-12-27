/* eslint-disable import/no-dynamic-require,node/no-extraneous-require */
// CSV as it was with fast-csv and Day.js, to compare with. What lib/csv corrects is put right here too, so that
// the tests see all the other differences. Each correction has a test of its own in own-csv.spec.js
const fastCsv = require('fast-csv');
const {Transform, PassThrough} = require('stream');
const dayjs = require('dayjs').extend(require('dayjs/plugin/customParseFormat')).extend(require('dayjs/plugin/utc'));

const scannerOf = () => {
  const path = require.resolve('@fast-csv/parse', {paths: [require.resolve('fast-csv')]});
  return require(path.replace(/index\.js$/, 'parser/Scanner.js')).Scanner;
};

// a \r at the end of a piece may have its \n in the next one, after a comment too
const {prototype: scanner} = scannerOf();
const {advancePastLine} = scanner;
scanner.advancePastLine = function() {
  const {cursor} = this;
  const result = advancePastLine.call(this);
  if (!result || !this.hasMoreData || this.hasMoreCharacters || this.line[this.cursor - 1] !== '\r') return result;
  this.cursor = cursor;
  return null;
};

const parse = options => {
  const stream = fastCsv.parse(options);
  const {parser, headerTransformer} = stream;
  // the byte order mark is only at the start of the file
  const old = parser.parse.bind(parser);
  let isStart = true;
  parser.parse = (line, hasMore) => {
    const extra = !isStart && line[0] === '\ufeff' ? '\ufeff' : '';
    isStart = false;
    return old(extra + line, hasMore);
  };
  // two columns without a name are two columns
  headerTransformer.mapHeaders = row => ({row});
  return stream;
};

const VALUES = {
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
const FORMATS = ['YYYY-MM-DD[T]HH:mm:ssZ', 'YYYY-MM-DD[T]HH:mm:ss', 'MM-DD-YYYY', 'YYYY-MM-DD'];

const readDate = (text, formats) => {
  for (const format of formats) {
    const date = dayjs(text, format, true);
    if (date.isValid()) return new Date(date.valueOf());
  }
  return undefined;
};

const read = (workbook, stream, options = {}) =>
  new Promise((resolve, reject) => {
    const worksheet = workbook.addWorksheet(options.sheetName);
    const map =
      options.map ||
      (text => {
        if (text === '') return null;
        if (/^\s+$/.test(text)) return text;
        const number = Number(text);
        if (!Number.isNaN(number) && number !== Infinity) return number;
        const date = readDate(text, options.dateFormats || FORMATS);
        if (date) return date;
        return Object.prototype.hasOwnProperty.call(VALUES, text) ? VALUES[text] : text;
      });
    let headers = null;
    const parser = parse(options.parserOptions)
      .on('headers', names => {
        headers = names.map((name, index) => ({name, index})).filter(({name}) => name !== undefined);
        worksheet.columns = headers.map(({name}) => ({header: name, key: name}));
      })
      .on('data', ({row, ...data}) => {
        const values = row || Object.values(data);
        worksheet.addRow(headers ? headers.map(({index}) => map(values[index] === undefined ? '' : values[index], index)) : values.map(map));
      })
      .on('end', () => resolve(worksheet))
      .on('error', reject);
    stream.pipe(parser);
  });

const format = options => {
  const stream = fastCsv.format(options);
  const {fieldFormatter, formatterOptions} = stream.rowFormatter;
  const {escapedQuote, delimiter} = formatterOptions;
  const quote = `${formatterOptions.quote}`;
  // neither the quote nor the delimiter is a regular expression
  const special = fieldFormatter.ESCAPE_REGEXP;
  fieldFormatter.ESCAPE_REGEXP = {[Symbol.search]: text => (delimiter && text.includes(delimiter) ? 0 : text.search(special))};
  fieldFormatter.REPLACE_REGEXP = {[Symbol.replace]: text => text.split(quote).join(escapedQuote)};
  return stream;
};

const dateText = (value, {dateFormat, dateUTC}) => (dateUTC ? dayjs.utc(value) : dayjs(value)).format(dateFormat || undefined);

const write = (workbook, options = {}) =>
  new Promise((resolve, reject) => {
    const worksheet = workbook.getWorksheet(options.sheetName || options.sheetId);
    const stream = format(options.formatterOptions);
    const isOther = /^(latin1|binary|ascii|ucs-?2|utf-?16le)$/i.test(options.encoding);
    const encoder = new Transform({
      transform(chunk, _, callback) {
        callback(null, isOther ? Buffer.from(chunk.toString(), options.encoding) : chunk);
      },
    });
    const all = [];
    stream
      .on('error', reject)
      .pipe(encoder)
      .pipe(new PassThrough())
      .on('data', chunk => all.push(chunk))
      .on('end', () => resolve(Buffer.concat(all)));
    const map =
      options.map ||
      (value => {
        if (!value || typeof value !== 'object') return value;
        if (value.text || value.hyperlink) return value.hyperlink || value.text || '';
        if (value.formula || value.sharedFormula || value.shareType || value.result) {
          const {result} = value;
          return result === undefined || result === null || Number.isNaN(result) ? '' : result;
        }
        if (value instanceof Date) return dateText(value, options);
        return value.error || JSON.stringify(value);
      });
    const includeEmptyRows = options.includeEmptyRows === undefined || options.includeEmptyRows;
    let lastRow = 1;
    if (worksheet) {
      worksheet.eachRow((row, rowNumber) => {
        if (includeEmptyRows) while (lastRow++ < rowNumber - 1) stream.write([]);
        const {values} = row;
        values.shift();
        stream.write(values.map(map));
        lastRow = rowNumber;
      });
    }
    stream.end();
  });

module.exports = {read, write, readDate, dateText};
