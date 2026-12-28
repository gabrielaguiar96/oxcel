// The text of a CSV, row by row, with the options of fast-csv 4.3
const {escapeRegExp, withDefaults} = require('./options');

const DEFAULTS = {
  delimiter: ',',
  rowDelimiter: '\n',
  quote: '"',
  quoteColumns: false,
  headers: null,
  includeEndRowDelimiter: false,
  writeBOM: false,
  BOM: '\ufeff',
  alwaysWriteHeaders: false,
};

const optionsOf = own => {
  const options = withDefaults(DEFAULTS, own);
  if (options.quoteHeaders === undefined) options.quoteHeaders = options.quoteColumns;
  if (options.quote === true) options.quote = '"';
  if (options.quote === false) options.quote = '';
  if (typeof options.escape !== 'string') options.escape = options.quote;
  return options;
};

// [[name, value], ...]
const isPairs = row => Array.isArray(row) && Array.isArray(row[0]) && row[0].length === 2;

// gives [names, isRow]. `isRow` says that the names are the row
const namesOf = row => {
  if (isPairs(row)) return [row.map(([name]) => name), false];
  return Array.isArray(row) ? [row, true] : [Object.keys(row), false];
};

class Formatter {
  constructor(own) {
    const options = optionsOf(own);
    const {delimiter, rowDelimiter, quote, escape, headers, writeHeaders, transform} = options;
    this.options = options;
    this.quote = quote;
    this.pair = `${escape}${quote}`;
    this.rowDelimiter = rowDelimiter === null ? '' : rowDelimiter;
    this.count = 0;
    this.needsBOM = options.writeBOM;
    // `headers: true` is the first row
    this.needsHeaders = !!headers && (writeHeaders === undefined || writeHeaders === null ? true : writeHeaders);
    this.hasNames = this.needsHeaders;
    this.names = Array.isArray(headers) ? headers : null;

    // What needs quotes. fast-csv has a | there too. It forgets a delimiter that means something in a regular expression
    const special = `[${delimiter}${escapeRegExp(this.rowDelimiter)}|\r|\n]`;
    // eslint-disable-next-line no-new
    new RegExp(special);
    this.special = new RegExp(delimiter ? `${special}|${escapeRegExp(delimiter)}` : special);
    this.unusual = new RegExp(`\\0|${this.special.source}${quote === '' ? '' : `|${escapeRegExp(quote)}`}`);

    if (transform) {
      if (typeof transform !== 'function') throw new TypeError('The transform should be a function');
      this.transform = transform;
    }
  }

  // the `transform` gets a callback
  get isLater() {
    return !!this.transform && this.transform.length !== 1;
  }

  write(row) {
    return this.changedText(this.transform ? this.transform(row) : row);
  }

  // `callback(error, text)` comes when the `transform` has an answer
  writeLater(row, callback) {
    this.transform(row, (error, changed) => {
      let text;
      try {
        if (!error) text = this.changedText(changed);
      } catch (failure) {
        error = failure;
      }
      callback(error, text);
    });
  }

  changedText(row) {
    let start = '';
    if (this.needsBOM) {
      start = this.options.BOM;
      this.needsBOM = false;
    }
    return row ? start + this.rowText(row) : start;
  }

  rowText(row) {
    let text = '';
    let isNames = false;
    if (!this.names) {
      const [names, isRow] = namesOf(row);
      this.names = names;
      isNames = isRow && this.hasNames;
    }
    if (this.needsHeaders) {
      text = this.columnsText(this.names, this.options.quoteHeaders);
      this.needsHeaders = false;
    }
    return isNames ? text : text + this.columnsText(this.columnsOf(row), this.options.quoteColumns);
  }

  columnsOf(row) {
    if (!Array.isArray(row)) return this.names.map(name => row[name]);
    if (isPairs(row)) return this.names.map((_, i) => (row[i] ? row[i][1] : ''));
    return this.hasNames ? this.names.map((_, i) => row[i]) : row;
  }

  columnsText(columns, quotes) {
    const {delimiter} = this.options;
    let text = this.count++ ? this.rowDelimiter : '';
    for (let i = 0; i < columns.length; i++) {
      if (i) text += delimiter;
      const value = columns[i];
      // a hole has no quotes, whatever the options say
      if (quotes !== false && i in columns) text += this.fieldText(value, this.isQuoted(quotes, i));
      else if (value !== undefined && value !== null) text += this.fieldText(value, false);
    }
    return text;
  }

  isQuoted(quotes, i) {
    if (typeof quotes === 'boolean') return quotes;
    return Array.isArray(quotes) ? quotes[i] : quotes[this.names[i]];
  }

  fieldText(value, isQuoted) {
    let text = value === undefined || value === null ? '' : `${value}`;
    const {quote} = this;
    if (this.unusual.test(text)) {
      text = text.replace(/\0/g, '');
      if (quote !== '' && text.includes(quote)) return quote + text.split(quote).join(this.pair) + quote;
      if (this.special.test(text)) return quote + text + quote;
    }
    return isQuoted ? quote + text + quote : text;
  }

  // what comes after the last row
  end() {
    const {alwaysWriteHeaders, includeEndRowDelimiter, quoteHeaders} = this.options;
    let text = '';
    if (alwaysWriteHeaders && !this.count) {
      if (!this.names) {
        throw new Error('`alwaysWriteHeaders` option is set to true but `headers` option not provided.');
      }
      text = this.columnsText(this.names, quoteHeaders);
    }
    return includeEndRowDelimiter ? text + this.rowDelimiter : text;
  }
}

module.exports = Formatter;
