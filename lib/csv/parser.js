/* eslint-disable */
// Reads CSV. This is the code of @fast-csv/parse 4.3.6, in one file and without the packages lodash.* that
// it needs: npm warns about one of them at every installation. The newer versions of fast-csv write
// and refuse other files. The behavior must stay as it is.
//
// https://github.com/C2FO/fast-csv
//
// The MIT License
//
// Copyright (c) 2011-2019 C2FO
//
// Permission is hereby granted, free of charge, to any person obtaining a copy
// of this software and associated documentation files (the "Software"), to deal
// in the Software without restriction, including without limitation the rights
// to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
// copies of the Software, and to permit persons to whom the Software is
// furnished to do so, subject to the following conditions:
//
// The above copyright notice and this permission notice shall be included in
// all copies or substantial portions of the Software.
//
// THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
// IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
// FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
// AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
// LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
// OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
// THE SOFTWARE.
const {Transform} = require('stream');
const {StringDecoder} = require('string_decoder');

const isMissing = value => value === null || value === undefined;
const escapeRegExp = text =>
  (isMissing(text) ? '' : String(text)).replace(/[\\^$.*+?()[\]{}|]/g, '\\$&');

class ParserOptions {
  constructor(opts) {
    this.objectMode = true;
    this.delimiter = ',';
    this.ignoreEmpty = false;
    this.quote = '"';
    this.escape = null;
    this.escapeChar = this.quote;
    this.comment = null;
    this.supportsComments = false;
    this.ltrim = false;
    this.rtrim = false;
    this.trim = false;
    this.headers = null;
    this.renameHeaders = false;
    this.strictColumnHandling = false;
    this.discardUnmappedColumns = false;
    this.carriageReturn = '\r';
    this.encoding = 'utf8';
    this.limitRows = false;
    this.maxRows = 0;
    this.skipLines = 0;
    this.skipRows = 0;
    Object.assign(this, opts || {});
    if (this.delimiter.length > 1) {
      throw new Error('delimiter option must be one character long');
    }
    this.escapedDelimiter = escapeRegExp(this.delimiter);
    this.escapeChar = isMissing(this.escape) ? this.quote : this.escape;
    this.supportsComments = !isMissing(this.comment);
    this.NEXT_TOKEN_REGEXP = new RegExp(`([^\\s]|\\r\\n|\\n|\\r|${this.escapedDelimiter})`);
    if (this.maxRows > 0) {
      this.limitRows = true;
    }
  }
}

const isSyncTransform = transform => transform.length === 1;
const isSyncValidate = validate => validate.length === 1;

class Token {
  constructor(tokenArgs) {
    this.token = tokenArgs.token;
    this.startCursor = tokenArgs.startCursor;
    this.endCursor = tokenArgs.endCursor;
  }
  static isTokenRowDelimiter(token) {
    const content = token.token;
    return content === '\r' || content === '\n' || content === '\r\n';
  }
  static isTokenCarriageReturn(token, parserOptions) {
    return token.token === parserOptions.carriageReturn;
  }
  static isTokenComment(token, parserOptions) {
    return parserOptions.supportsComments && !!token && token.token === parserOptions.comment;
  }
  static isTokenEscapeCharacter(token, parserOptions) {
    return token.token === parserOptions.escapeChar;
  }
  static isTokenQuote(token, parserOptions) {
    return token.token === parserOptions.quote;
  }
  static isTokenDelimiter(token, parserOptions) {
    return token.token === parserOptions.delimiter;
  }
}

const ROW_DELIMITER = /((?:\r\n)|\n|\r)/;
class Scanner {
  constructor(args) {
    this.cursor = 0;
    this.line = args.line;
    this.lineLength = this.line.length;
    this.parserOptions = args.parserOptions;
    this.hasMoreData = args.hasMoreData;
    this.cursor = args.cursor || 0;
  }
  get hasMoreCharacters() {
    return this.lineLength > this.cursor;
  }
  get nextNonSpaceToken() {
    const {lineFromCursor} = this;
    const regex = this.parserOptions.NEXT_TOKEN_REGEXP;
    if (lineFromCursor.search(regex) === -1) {
      return null;
    }
    const match = regex.exec(lineFromCursor);
    if (match == null) {
      return null;
    }
    const token = match[1];
    const startCursor = this.cursor + (match.index || 0);
    return new Token({
      token,
      startCursor,
      endCursor: startCursor + token.length - 1,
    });
  }
  get nextCharacterToken() {
    const {cursor, lineLength} = this;
    if (lineLength <= cursor) {
      return null;
    }
    return new Token({
      token: this.line[cursor],
      startCursor: cursor,
      endCursor: cursor,
    });
  }
  get lineFromCursor() {
    return this.line.substr(this.cursor);
  }
  advancePastLine() {
    const match = ROW_DELIMITER.exec(this.lineFromCursor);
    if (!match) {
      if (this.hasMoreData) {
        return null;
      }
      this.cursor = this.lineLength;
      return this;
    }
    this.cursor += (match.index || 0) + match[0].length;
    return this;
  }
  advanceTo(cursor) {
    this.cursor = cursor;
    return this;
  }
  advanceToToken(token) {
    this.cursor = token.startCursor;
    return this;
  }
  advancePastToken(token) {
    this.cursor = token.endCursor + 1;
    return this;
  }
  truncateToCursor() {
    this.line = this.lineFromCursor;
    this.lineLength = this.line.length;
    this.cursor = 0;
    return this;
  }
}

class ColumnFormatter {
  constructor(parserOptions) {
    if (parserOptions.trim) {
      this.format = col => col.trim();
    } else if (parserOptions.ltrim) {
      this.format = col => col.trimLeft();
    } else if (parserOptions.rtrim) {
      this.format = col => col.trimRight();
    } else {
      this.format = col => col;
    }
  }
}

class NonQuotedColumnParser {
  constructor(parserOptions) {
    this.parserOptions = parserOptions;
    this.columnFormatter = new ColumnFormatter(parserOptions);
  }
  parse(scanner) {
    if (!scanner.hasMoreCharacters) {
      return null;
    }
    const {parserOptions} = this;
    const characters = [];
    let nextToken = scanner.nextCharacterToken;
    for (; nextToken; nextToken = scanner.nextCharacterToken) {
      if (
        Token.isTokenDelimiter(nextToken, parserOptions) ||
        Token.isTokenRowDelimiter(nextToken)
      ) {
        break;
      }
      characters.push(nextToken.token);
      scanner.advancePastToken(nextToken);
    }
    return this.columnFormatter.format(characters.join(''));
  }
}

class QuotedColumnParser {
  constructor(parserOptions) {
    this.parserOptions = parserOptions;
    this.columnFormatter = new ColumnFormatter(parserOptions);
  }
  parse(scanner) {
    if (!scanner.hasMoreCharacters) {
      return null;
    }
    const originalCursor = scanner.cursor;
    const {foundClosingQuote, col} = this.gatherDataBetweenQuotes(scanner);
    if (!foundClosingQuote) {
      // reset the cursor to the original
      scanner.advanceTo(originalCursor);
      // if we didnt find a closing quote but we potentially have more data then skip the parsing
      // and return the original scanner.
      if (!scanner.hasMoreData) {
        throw new Error(
          `Parse Error: missing closing: '${
            this.parserOptions.quote || ''
          }' in line: at '${scanner.lineFromCursor.replace(/[\r\n]/g, "\\n'")}'`
        );
      }
      return null;
    }
    this.checkForMalformedColumn(scanner);
    return col;
  }
  gatherDataBetweenQuotes(scanner) {
    const {parserOptions} = this;
    let foundStartingQuote = false;
    let foundClosingQuote = false;
    const characters = [];
    let nextToken = scanner.nextCharacterToken;
    for (; !foundClosingQuote && nextToken !== null; nextToken = scanner.nextCharacterToken) {
      const isQuote = Token.isTokenQuote(nextToken, parserOptions);
      // ignore first quote
      if (!foundStartingQuote && isQuote) {
        foundStartingQuote = true;
      } else if (foundStartingQuote) {
        if (Token.isTokenEscapeCharacter(nextToken, parserOptions)) {
          // advance past the escape character so we can get the next one in line
          scanner.advancePastToken(nextToken);
          const tokenFollowingEscape = scanner.nextCharacterToken;
          // if the character following the escape is a quote character then just add
          // the quote and advance to that character
          if (
            tokenFollowingEscape !== null &&
            (Token.isTokenQuote(tokenFollowingEscape, parserOptions) ||
              Token.isTokenEscapeCharacter(tokenFollowingEscape, parserOptions))
          ) {
            characters.push(tokenFollowingEscape.token);
            nextToken = tokenFollowingEscape;
          } else if (isQuote) {
            // if the escape is also a quote then we found our closing quote and finish early
            foundClosingQuote = true;
          } else {
            // other wise add the escape token to the characters since it wast escaping anything
            characters.push(nextToken.token);
          }
        } else if (isQuote) {
          // we found our closing quote!
          foundClosingQuote = true;
        } else {
          // add the token to the characters
          characters.push(nextToken.token);
        }
      }
      scanner.advancePastToken(nextToken);
    }
    return {col: this.columnFormatter.format(characters.join('')), foundClosingQuote};
  }
  checkForMalformedColumn(scanner) {
    const {parserOptions} = this;
    const {nextNonSpaceToken} = scanner;
    if (nextNonSpaceToken) {
      const isNextTokenADelimiter = Token.isTokenDelimiter(nextNonSpaceToken, parserOptions);
      const isNextTokenARowDelimiter = Token.isTokenRowDelimiter(nextNonSpaceToken);
      if (!(isNextTokenADelimiter || isNextTokenARowDelimiter)) {
        // if the final quote was NOT followed by a column (,) or row(\n) delimiter then its a bad column
        // tldr: only part of the column was quoted
        const linePreview = scanner.lineFromCursor.substr(0, 10).replace(/[\r\n]/g, "\\n'");
        throw new Error(
          `Parse Error: expected: '${parserOptions.escapedDelimiter}' OR new line got: '${nextNonSpaceToken.token}'. at '${linePreview}`
        );
      }
      scanner.advanceToToken(nextNonSpaceToken);
    } else if (!scanner.hasMoreData) {
      scanner.advancePastLine();
    }
  }
}

class ColumnParser {
  constructor(parserOptions) {
    this.parserOptions = parserOptions;
    this.quotedColumnParser = new QuotedColumnParser(parserOptions);
    this.nonQuotedColumnParser = new NonQuotedColumnParser(parserOptions);
  }
  parse(scanner) {
    const {nextNonSpaceToken} = scanner;
    if (nextNonSpaceToken !== null && Token.isTokenQuote(nextNonSpaceToken, this.parserOptions)) {
      scanner.advanceToToken(nextNonSpaceToken);
      return this.quotedColumnParser.parse(scanner);
    }
    return this.nonQuotedColumnParser.parse(scanner);
  }
}

const EMPTY_STRING = '';
class RowParser {
  constructor(parserOptions) {
    this.parserOptions = parserOptions;
    this.columnParser = new ColumnParser(parserOptions);
  }
  static isEmptyRow(row) {
    return row.join(EMPTY_STRING).replace(/\s+/g, EMPTY_STRING) === EMPTY_STRING;
  }
  parse(scanner) {
    const {parserOptions} = this;
    const {hasMoreData} = scanner;
    const currentScanner = scanner;
    const columns = [];
    let currentToken = this.getStartToken(currentScanner, columns);
    while (currentToken) {
      if (Token.isTokenRowDelimiter(currentToken)) {
        currentScanner.advancePastToken(currentToken);
        // if ends with CR and there is more data, keep unparsed due to possible
        // coming LF in CRLF
        if (
          !currentScanner.hasMoreCharacters &&
          Token.isTokenCarriageReturn(currentToken, parserOptions) &&
          hasMoreData
        ) {
          return null;
        }
        currentScanner.truncateToCursor();
        return columns;
      }
      if (!this.shouldSkipColumnParse(currentScanner, currentToken, columns)) {
        const item = this.columnParser.parse(currentScanner);
        if (item === null) {
          return null;
        }
        columns.push(item);
      }
      currentToken = currentScanner.nextNonSpaceToken;
    }
    if (!hasMoreData) {
      currentScanner.truncateToCursor();
      return columns;
    }
    return null;
  }
  getStartToken(scanner, columns) {
    const currentToken = scanner.nextNonSpaceToken;
    if (currentToken !== null && Token.isTokenDelimiter(currentToken, this.parserOptions)) {
      columns.push('');
      return scanner.nextNonSpaceToken;
    }
    return currentToken;
  }
  shouldSkipColumnParse(scanner, currentToken, columns) {
    const {parserOptions} = this;
    if (Token.isTokenDelimiter(currentToken, parserOptions)) {
      scanner.advancePastToken(currentToken);
      // if the delimiter is at the end of a line
      const nextToken = scanner.nextCharacterToken;
      if (
        !scanner.hasMoreCharacters ||
        (nextToken !== null && Token.isTokenRowDelimiter(nextToken))
      ) {
        columns.push('');
        return true;
      }
      if (nextToken !== null && Token.isTokenDelimiter(nextToken, parserOptions)) {
        columns.push('');
        return true;
      }
    }
    return false;
  }
}

class Parser {
  constructor(parserOptions) {
    this.parserOptions = parserOptions;
    this.rowParser = new RowParser(this.parserOptions);
  }
  static removeBOM(line) {
    // Catches EFBBBF (UTF-8 BOM) because the buffer-to-string
    // conversion translates it to FEFF (UTF-16 BOM)
    if (line && line.charCodeAt(0) === 0xfeff) {
      return line.slice(1);
    }
    return line;
  }
  parse(line, hasMoreData) {
    const scanner = new Scanner({
      line: Parser.removeBOM(line),
      parserOptions: this.parserOptions,
      hasMoreData,
    });
    if (this.parserOptions.supportsComments) {
      return this.parseWithComments(scanner);
    }
    return this.parseWithoutComments(scanner);
  }
  parseWithoutComments(scanner) {
    const rows = [];
    let shouldContinue = true;
    while (shouldContinue) {
      shouldContinue = this.parseRow(scanner, rows);
    }
    return {line: scanner.line, rows};
  }
  parseWithComments(scanner) {
    const {parserOptions} = this;
    const rows = [];
    for (
      let nextToken = scanner.nextCharacterToken;
      nextToken !== null;
      nextToken = scanner.nextCharacterToken
    ) {
      if (Token.isTokenComment(nextToken, parserOptions)) {
        const cursor = scanner.advancePastLine();
        if (cursor === null) {
          return {line: scanner.lineFromCursor, rows};
        }
        if (!scanner.hasMoreCharacters) {
          return {line: scanner.lineFromCursor, rows};
        }
        scanner.truncateToCursor();
      } else if (!this.parseRow(scanner, rows)) {
        break;
      }
    }
    return {line: scanner.line, rows};
  }
  parseRow(scanner, rows) {
    const nextToken = scanner.nextNonSpaceToken;
    if (!nextToken) {
      return false;
    }
    const row = this.rowParser.parse(scanner);
    if (row === null) {
      return false;
    }
    if (this.parserOptions.ignoreEmpty && RowParser.isEmptyRow(row)) {
      return true;
    }
    rows.push(row);
    return true;
  }
}

class HeaderTransformer {
  constructor(parserOptions) {
    this.headers = null;
    this.receivedHeaders = false;
    this.shouldUseFirstRow = false;
    this.processedFirstRow = false;
    this.headersLength = 0;
    this.parserOptions = parserOptions;
    if (parserOptions.headers === true) {
      this.shouldUseFirstRow = true;
    } else if (Array.isArray(parserOptions.headers)) {
      this.setHeaders(parserOptions.headers);
    } else if (typeof parserOptions.headers === 'function') {
      this.headersTransform = parserOptions.headers;
    }
  }
  transform(row, cb) {
    if (!this.shouldMapRow(row)) {
      return cb(null, {row: null, isValid: true});
    }
    return cb(null, this.processRow(row));
  }
  shouldMapRow(row) {
    const {parserOptions} = this;
    if (!this.headersTransform && parserOptions.renameHeaders && !this.processedFirstRow) {
      if (!this.receivedHeaders) {
        throw new Error('Error renaming headers: new headers must be provided in an array');
      }
      this.processedFirstRow = true;
      return false;
    }
    if (!this.receivedHeaders && Array.isArray(row)) {
      if (this.headersTransform) {
        this.setHeaders(this.headersTransform(row));
      } else if (this.shouldUseFirstRow) {
        this.setHeaders(row);
      } else {
        // dont do anything with the headers if we didnt receive a transform or shouldnt use the first row.
        return true;
      }
      return false;
    }
    return true;
  }
  processRow(row) {
    if (!this.headers) {
      return {row: row, isValid: true};
    }
    const {parserOptions} = this;
    if (!parserOptions.discardUnmappedColumns && row.length > this.headersLength) {
      if (!parserOptions.strictColumnHandling) {
        throw new Error(
          `Unexpected Error: column header mismatch expected: ${this.headersLength} columns got: ${row.length}`
        );
      }
      return {
        row: row,
        isValid: false,
        reason: `Column header mismatch expected: ${this.headersLength} columns got: ${row.length}`,
      };
    }
    if (parserOptions.strictColumnHandling && row.length < this.headersLength) {
      return {
        row: row,
        isValid: false,
        reason: `Column header mismatch expected: ${this.headersLength} columns got: ${row.length}`,
      };
    }
    return {row: this.mapHeaders(row), isValid: true};
  }
  mapHeaders(row) {
    const rowMap = {};
    const {headers, headersLength} = this;
    for (let i = 0; i < headersLength; i += 1) {
      const header = headers[i];
      if (header !== undefined) {
        const val = row[i];
        if (val === undefined) {
          rowMap[header] = '';
        } else {
          rowMap[header] = val;
        }
      }
    }
    return rowMap;
  }
  setHeaders(headers) {
    const filteredHeaders = headers.filter(h => !!h);
    if (new Set(filteredHeaders).size !== filteredHeaders.length) {
      const counts = Object.create(null);
      filteredHeaders.forEach(h => {
        counts[h] = (counts[h] || 0) + 1;
      });
      const duplicates = Object.keys(counts).filter(dup => counts[dup] > 1);
      throw new Error(`Duplicate headers found ${JSON.stringify(duplicates)}`);
    }
    this.headers = headers;
    this.receivedHeaders = true;
    this.headersLength = (this.headers && this.headers.length) || 0;
  }
}

class RowTransformerValidator {
  constructor() {
    this._rowTransform = null;
    this._rowValidator = null;
  }
  static createTransform(transformFunction) {
    if (isSyncTransform(transformFunction)) {
      return (row, cb) => {
        let transformed = null;
        try {
          transformed = transformFunction(row);
        } catch (e) {
          return cb(e);
        }
        return cb(null, transformed);
      };
    }
    return transformFunction;
  }
  static createValidator(validateFunction) {
    if (isSyncValidate(validateFunction)) {
      return (row, cb) => {
        cb(null, {row, isValid: validateFunction(row)});
      };
    }
    return (row, cb) => {
      validateFunction(row, (err, isValid, reason) => {
        if (err) {
          return cb(err);
        }
        if (isValid) {
          return cb(null, {row, isValid, reason});
        }
        return cb(null, {row, isValid: false, reason});
      });
    };
  }
  set rowTransform(transformFunction) {
    if (typeof transformFunction !== 'function') {
      throw new TypeError('The transform should be a function');
    }
    this._rowTransform = RowTransformerValidator.createTransform(transformFunction);
  }
  set rowValidator(validateFunction) {
    if (typeof validateFunction !== 'function') {
      throw new TypeError('The validate should be a function');
    }
    this._rowValidator = RowTransformerValidator.createValidator(validateFunction);
  }
  transformAndValidate(row, cb) {
    return this.callTransformer(row, (transformErr, transformedRow) => {
      if (transformErr) {
        return cb(transformErr);
      }
      if (!transformedRow) {
        return cb(null, {row: null, isValid: true});
      }
      return this.callValidator(transformedRow, (validateErr, validationResult) => {
        if (validateErr) {
          return cb(validateErr);
        }
        if (validationResult && !validationResult.isValid) {
          return cb(null, {row: transformedRow, isValid: false, reason: validationResult.reason});
        }
        return cb(null, {row: transformedRow, isValid: true});
      });
    });
  }
  callTransformer(row, cb) {
    if (!this._rowTransform) {
      return cb(null, row);
    }
    return this._rowTransform(row, cb);
  }
  callValidator(row, cb) {
    if (!this._rowValidator) {
      return cb(null, {row, isValid: true});
    }
    return this._rowValidator(row, cb);
  }
}

class CsvParserStream extends Transform {
  constructor(parserOptions) {
    super({objectMode: parserOptions.objectMode});
    this.lines = '';
    this.rowCount = 0;
    this.parsedRowCount = 0;
    this.parsedLineCount = 0;
    this.endEmitted = false;
    this.headersEmitted = false;
    this.parserOptions = parserOptions;
    this.parser = new Parser(parserOptions);
    this.headerTransformer = new HeaderTransformer(parserOptions);
    this.decoder = new StringDecoder(parserOptions.encoding);
    this.rowTransformerValidator = new RowTransformerValidator();
  }
  get hasHitRowLimit() {
    return this.parserOptions.limitRows && this.rowCount >= this.parserOptions.maxRows;
  }
  get shouldEmitRows() {
    return this.parsedRowCount > this.parserOptions.skipRows;
  }
  get shouldSkipLine() {
    return this.parsedLineCount <= this.parserOptions.skipLines;
  }
  transform(transformFunction) {
    this.rowTransformerValidator.rowTransform = transformFunction;
    return this;
  }
  validate(validateFunction) {
    this.rowTransformerValidator.rowValidator = validateFunction;
    return this;
  }
  emit(event, ...rest) {
    if (event === 'end') {
      if (!this.endEmitted) {
        this.endEmitted = true;
        super.emit('end', this.rowCount);
      }
      return false;
    }
    return super.emit(event, ...rest);
  }
  _transform(data, encoding, done) {
    // if we have hit our maxRows parsing limit then skip parsing
    if (this.hasHitRowLimit) {
      return done();
    }
    const wrappedCallback = CsvParserStream.wrapDoneCallback(done);
    try {
      const {lines} = this;
      const newLine = lines + this.decoder.write(data);
      const rows = this.parse(newLine, true);
      return this.processRows(rows, wrappedCallback);
    } catch (e) {
      return wrappedCallback(e);
    }
  }
  _flush(done) {
    const wrappedCallback = CsvParserStream.wrapDoneCallback(done);
    // if we have hit our maxRows parsing limit then skip parsing
    if (this.hasHitRowLimit) {
      return wrappedCallback();
    }
    try {
      const newLine = this.lines + this.decoder.end();
      const rows = this.parse(newLine, false);
      return this.processRows(rows, wrappedCallback);
    } catch (e) {
      return wrappedCallback(e);
    }
  }
  parse(data, hasMoreData) {
    if (!data) {
      return [];
    }
    const {line, rows} = this.parser.parse(data, hasMoreData);
    this.lines = line;
    return rows;
  }
  processRows(rows, cb) {
    const rowsLength = rows.length;
    const iterate = i => {
      const callNext = err => {
        if (err) {
          return cb(err);
        }
        if (i % 100 === 0) {
          // incase the transform are sync insert a next tick to prevent stack overflow
          setImmediate(() => iterate(i + 1));
          return undefined;
        }
        return iterate(i + 1);
      };
      this.checkAndEmitHeaders();
      // if we have emitted all rows or we have hit the maxRows limit option
      // then end
      if (i >= rowsLength || this.hasHitRowLimit) {
        return cb();
      }
      this.parsedLineCount += 1;
      if (this.shouldSkipLine) {
        return callNext();
      }
      const row = rows[i];
      this.rowCount += 1;
      this.parsedRowCount += 1;
      const nextRowCount = this.rowCount;
      return this.transformRow(row, (err, transformResult) => {
        if (err) {
          this.rowCount -= 1;
          return callNext(err);
        }
        if (!transformResult) {
          return callNext(new Error('expected transform result'));
        }
        if (!transformResult.isValid) {
          this.emit('data-invalid', transformResult.row, nextRowCount, transformResult.reason);
        } else if (transformResult.row) {
          return this.pushRow(transformResult.row, callNext);
        }
        return callNext();
      });
    };
    iterate(0);
  }
  transformRow(parsedRow, cb) {
    try {
      this.headerTransformer.transform(parsedRow, (err, withHeaders) => {
        if (err) {
          return cb(err);
        }
        if (!withHeaders) {
          return cb(new Error('Expected result from header transform'));
        }
        if (!withHeaders.isValid) {
          if (this.shouldEmitRows) {
            return cb(null, {isValid: false, row: parsedRow});
          }
          // skipped because of skipRows option remove from total row count
          return this.skipRow(cb);
        }
        if (withHeaders.row) {
          if (this.shouldEmitRows) {
            return this.rowTransformerValidator.transformAndValidate(withHeaders.row, cb);
          }
          // skipped because of skipRows option remove from total row count
          return this.skipRow(cb);
        }
        // this is a header row dont include in the rowCount or parsedRowCount
        this.rowCount -= 1;
        this.parsedRowCount -= 1;
        return cb(null, {row: null, isValid: true});
      });
    } catch (e) {
      cb(e);
    }
  }
  checkAndEmitHeaders() {
    if (!this.headersEmitted && this.headerTransformer.headers) {
      this.headersEmitted = true;
      this.emit('headers', this.headerTransformer.headers);
    }
  }
  skipRow(cb) {
    // skipped because of skipRows option remove from total row count
    this.rowCount -= 1;
    return cb(null, {row: null, isValid: true});
  }
  pushRow(row, cb) {
    try {
      if (!this.parserOptions.objectMode) {
        this.push(JSON.stringify(row));
      } else {
        this.push(row);
      }
      cb();
    } catch (e) {
      cb(e);
    }
  }
  static wrapDoneCallback(done) {
    let errorCalled = false;
    return (err, ...args) => {
      if (err) {
        if (errorCalled) {
          throw err;
        }
        errorCalled = true;
        done(err);
        return;
      }
      done(...args);
    };
  }
}

module.exports = options => new CsvParserStream(new ParserOptions(options));
