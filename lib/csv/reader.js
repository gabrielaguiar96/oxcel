// A stream that takes the bytes of a CSV and gives its rows to a function, with the options of fast-csv 4.3
const {Writable} = require('stream');
const {StringDecoder} = require('string_decoder');
const Rows = require('./parser');
const {withDefaults} = require('./options');
const soon = require('../utils/soon');

const DEFAULTS = {
  delimiter: ',',
  ignoreEmpty: false,
  quote: '"',
  escape: null,
  comment: null,
  ltrim: false,
  rtrim: false,
  trim: false,
  headers: null,
  renameHeaders: false,
  strictColumnHandling: false,
  discardUnmappedColumns: false,
  encoding: 'utf8',
  maxRows: 0,
  skipLines: 0,
  skipRows: 0,
};

// after so many rows and pieces the other work of the process has its turn
const TURN = 100;

// the names that are there more than once
const checkNames = names => {
  const known = names.filter(name => !!name);
  if (new Set(known).size === known.length) return;
  const counts = Object.create(null);
  known.forEach(name => {
    counts[name] = (counts[name] || 0) + 1;
  });
  const twice = Object.keys(counts).filter(name => counts[name] > 1);
  throw new Error(`Duplicate headers found ${JSON.stringify(twice)}`);
};

class Reader extends Writable {
  // `onHeaders` gets the names, and `onRow` a list with the text of each field. With names, it is as long as they are
  constructor(own, {onHeaders, onRow}) {
    const options = withDefaults(DEFAULTS, own);
    const {delimiter, encoding, headers} = options;
    // `objectMode` of fast-csv is about its output, that nobody sees here. With it, a text can come in too
    super({objectMode: options.objectMode === undefined ? true : !!options.objectMode});
    if (delimiter.length !== 1) throw new Error('delimiter option must be one character long');
    this.options = options;
    this.onHeaders = onHeaders;
    this.onRow = onRow;

    this.decoder = new StringDecoder(encoding);
    this.parser = new Rows(options);
    this.isStart = true;

    this.names = null;
    this.hasGivenNames = false;
    this.hasSkippedNames = false;
    if (Array.isArray(headers)) this.setNames(headers);

    // rows of the file, those that are not the names, and those that are not skipped
    this.lines = 0;
    this.rows = 0;
    this.count = 0;
    this.work = 0;
  }

  get isFull() {
    const {maxRows} = this.options;
    return maxRows > 0 && this.count >= maxRows;
  }

  _write(chunk, encoding, done) {
    this.read(() => this.decoder.write(chunk), false, done);
  }

  _final(done) {
    this.read(() => this.decoder.end(), true, done);
  }

  read(textOf, isLast, done) {
    // nobody needs the rest, but the source has to come to its end
    if (this.isFull) {
      done();
      return;
    }
    let rows;
    try {
      let text = textOf();
      if (text && this.isStart) {
        this.isStart = false;
        // the byte order mark
        if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
      }
      // all the rows of a piece before the first one is used: with an error, none of them is
      rows = this.parser.parse(text, isLast);
    } catch (error) {
      done(error);
      return;
    }
    this.useRows(rows, 0, done);
  }

  useRows(rows, from, done) {
    try {
      this.giveNames();
      this.work++;
      for (let i = from; i < rows.length && !this.isFull; i++) {
        this.useRow(rows[i]);
        if (++this.work >= TURN) {
          this.work = 0;
          soon(() => this.useRows(rows, i + 1, done));
          return;
        }
      }
    } catch (error) {
      done(error);
      return;
    }
    if (this.work < TURN) done();
    else {
      this.work = 0;
      soon(done);
    }
  }

  useRow(row) {
    const {skipLines, skipRows} = this.options;
    if (++this.lines <= skipLines || this.takeNames(row)) return;
    const isWanted = ++this.rows > skipRows;
    const isGood = !this.names || this.fits(row);
    if (!isWanted) return;
    // a row that does not fit counts too
    this.count++;
    if (isGood) this.onRow(this.names ? this.names.map((_, i) => (row[i] === undefined ? '' : row[i])) : row);
  }

  // is this the row with the names?
  takeNames(row) {
    const {headers, renameHeaders} = this.options;
    const isFunction = typeof headers === 'function';
    if (!isFunction && renameHeaders && !this.hasSkippedNames) {
      if (!this.names) throw new Error('Error renaming headers: new headers must be provided in an array');
      this.hasSkippedNames = true;
      return true;
    }
    if (this.names || !(isFunction || headers === true)) return false;
    this.setNames(isFunction ? headers(row) : row);
    this.giveNames();
    return true;
  }

  setNames(names) {
    checkNames(names);
    this.names = names;
  }

  giveNames() {
    if (this.names && !this.hasGivenNames) {
      this.hasGivenNames = true;
      this.onHeaders(this.names);
    }
  }

  fits(row) {
    const {strictColumnHandling, discardUnmappedColumns} = this.options;
    const {length} = this.names;
    if (row.length > length && !discardUnmappedColumns) {
      if (strictColumnHandling) return false;
      throw new Error(`Unexpected Error: column header mismatch expected: ${length} columns got: ${row.length}`);
    }
    return !(strictColumnHandling && row.length < length);
  }
}

module.exports = Reader;
