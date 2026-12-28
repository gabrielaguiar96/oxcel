// Finds the rows in the text of a CSV, that comes in pieces. It reads what fast-csv 4.3 reads: a field may have
// spaces before and after its quotes, a row of nothing but spaces is empty, and a quote in the middle of a field
// is only a letter.
// `Rows` goes letter by letter and can stop at any of them, so nothing is read twice, however long a field is.
// Most rows are complete and simple, and `simpleRows` finds these much faster

const {escapeRegExp} = require('./options');

const LF = 10;
const CR = 13;

// \s of a regular expression
const isSpace = code =>
  code === 32 ||
  (code > 8 && code < 14) ||
  code === 0xa0 ||
  (code >= 0x1680 &&
    (code === 0x1680 ||
      (code >= 0x2000 && code <= 0x200a) ||
      code === 0x2028 ||
      code === 0x2029 ||
      code === 0x202f ||
      code === 0x205f ||
      code === 0x3000 ||
      code === 0xfeff));

// Where it stopped
const START = 0; // before a row
const FIRST = 1; // in the spaces that a row starts with
const DELIMITER = 2; // after a delimiter
const SPACES = 3; // in the spaces that another field starts with
const PLAIN = 4; // in a field without quotes
const QUOTED = 5; // in the quotes
const ESCAPE = 6; // after an escape in the quotes, that may be the quote at the end
const CLOSED = 7; // after the quotes
const RETURN = 8; // after a row that ends with \r. A \n may follow
const COMMENT = 9;
const COMMENT_RETURN = 10;

// fast-csv has the whole rest of the file in the message about a quote that never ends
const MAX_REST = 10000;
const PREVIEW = 10;

const inOneLine = text => text.replace(/[\r\n]/g, '\\n\'');

const codeOf = letter => (typeof letter === 'string' && letter.length === 1 ? letter.charCodeAt(0) : -1);

const formatterOf = ({trim, ltrim, rtrim}) => {
  if (trim) return text => text.trim();
  if (ltrim) return text => text.trimLeft();
  if (rtrim) return text => text.trimRight();
  return undefined;
};

class Rows {
  constructor(options) {
    const {delimiter, quote, escape, comment, ignoreEmpty} = options;
    this.delimiter = codeOf(delimiter);
    this.quote = codeOf(quote);
    this.escape = escape === null || escape === undefined ? this.quote : codeOf(escape);
    this.comment = codeOf(comment);
    // the spaces before a field are not looked at
    if (isSpace(this.quote) && ![LF, CR, this.delimiter].includes(this.quote)) this.quote = -1;
    this.ignoreEmpty = ignoreEmpty;
    this.format = formatterOf(options);
    this.options = options;
    // letters that mean two things
    this.isSimple = ![LF, CR, this.quote].includes(this.delimiter) && ![LF, CR].includes(this.quote);

    this.state = START;
    this.columns = [];
    // of the field where it stopped
    this.parts = [];
    // the text after the quote that is open, or after the one that closed
    this.rest = '';
  }

  // the rows that end in this piece
  parse(text, isLast) {
    const rows = [];
    let at = 0;
    while (at < text.length) {
      if (this.state === START && this.isSimple) at = this.simpleRows(text, at, rows);
      if (at < text.length) at = this.step(text, at, rows);
    }
    if (isLast) this.end(rows);
    return rows;
  }

  add(rows, row) {
    if (!this.ignoreEmpty || row.some(field => /\S/.test(field))) rows.push(row);
  }

  // Rows until one that is not complete, or not simple. Gives where that one starts
  simpleRows(text, start, rows) {
    const {delimiter, quote, comment, format} = this;
    const {length} = text;
    const hasPairs = this.escape === quote;
    const quoteText = quote < 0 ? '' : String.fromCharCode(quote);
    for (;;) {
      const row = [];
      let at = start;
      let code = text.charCodeAt(at);
      if (code === comment) return start;
      if (code !== LF && code !== CR) {
        for (;;) {
          // a field
          let value;
          if (code === quote) {
            if (!hasPairs) return start;
            let from = at + 1;
            let close = text.indexOf(quoteText, from);
            value = '';
            while (close >= 0 && text.charCodeAt(close + 1) === quote) {
              value += text.slice(from, close + 1);
              from = close + 2;
              close = text.indexOf(quoteText, from);
            }
            if (close < 0) return start;
            value = value ? value + text.slice(from, close) : text.slice(from, close);
            at = close + 1;
            code = text.charCodeAt(at);
            // spaces, or an error, or the end of the piece, where another quote may follow
            if (code !== delimiter && code !== LF && code !== CR) return start;
          } else {
            const from = at;
            if (isSpace(code) && code !== delimiter) {
              do {
                at++;
                code = text.charCodeAt(at);
              } while (isSpace(code) && code !== delimiter && code !== LF && code !== CR);
              // these spaces are not in the field
              if (code === quote || (!row.length && (code === delimiter || code === LF || code === CR))) return start;
            }
            while (code !== delimiter && code !== LF && code !== CR && at < length) {
              at++;
              code = text.charCodeAt(at);
            }
            if (at >= length) return start;
            value = text.slice(from, at);
          }
          row.push(format ? format(value) : value);
          if (code !== delimiter) break;
          at++;
          if (at >= length) return start;
          code = text.charCodeAt(at);
          if (code === LF || code === CR) {
            row.push('');
            break;
          }
        }
      }
      if (code === CR) {
        at++;
        if (at >= length) return start;
        if (text.charCodeAt(at) !== LF) at--;
      }
      this.add(rows, row);
      start = at + 1;
      if (start >= length) return start;
    }
  }

  // One step from where it stopped. Gives where the next one starts
  step(text, at, rows) {
    const {delimiter, quote, escape} = this;
    const {length} = text;
    const code = text.charCodeAt(at);
    switch (this.state) {
      case START:
        this.state = code === this.comment ? COMMENT : FIRST;
        return at;

      case FIRST:
      case SPACES: {
        const isFirst = this.state === FIRST;
        const end = this.skipSpaces(text, at);
        if (end > at) this.parts.push(text.slice(at, end));
        if (end === length) return end;
        const next = text.charCodeAt(end);
        if (isFirst && next === delimiter) {
          // these spaces are in no field
          this.parts = [];
          this.columns.push('');
          return this.endColumn(text, end, rows);
        }
        if (isFirst && (next === LF || next === CR)) return this.endRow(text, end, rows);
        if (next !== quote) {
          this.state = PLAIN;
          return end;
        }
        this.parts = [];
        this.rest = '';
        this.state = QUOTED;
        return end + 1;
      }

      case DELIMITER:
        if (code === LF || code === CR) {
          this.columns.push('');
          return this.endRow(text, at, rows);
        }
        if (code === delimiter) {
          this.columns.push('');
          return at + 1;
        }
        this.state = SPACES;
        return at;

      case PLAIN: {
        let end = at;
        while (end < length) {
          const next = text.charCodeAt(end);
          if (next === delimiter || next === LF || next === CR) break;
          end++;
        }
        if (end > at) this.parts.push(text.slice(at, end));
        if (end === length) return end;
        this.endField();
        return this.endColumn(text, end, rows);
      }

      case QUOTED:
        return this.quoted(text, at);

      case ESCAPE:
        this.state = QUOTED;
        if (code === quote || code === escape) {
          this.parts.push(text[at]);
          return this.keepRest(text, at, at + 1);
        }
        if (escape === quote) this.close();
        else this.parts.push(String.fromCharCode(escape));
        return at;

      case CLOSED: {
        const end = this.skipSpaces(text, at);
        if (end === length) {
          if (this.rest.length < PREVIEW) this.rest += text.slice(at, at + PREVIEW);
          return end;
        }
        const next = text.charCodeAt(end);
        if (next !== delimiter && next !== LF && next !== CR) {
          const preview = inOneLine((this.rest + text.slice(at, at + PREVIEW)).slice(0, PREVIEW));
          const expected = escapeRegExp(this.options.delimiter);
          throw new Error(`Parse Error: expected: '${expected}' OR new line got: '${text[end]}'. at '${preview}`);
        }
        return this.endColumn(text, end, rows);
      }

      case RETURN:
        this.finishRow(rows);
        return code === LF ? at + 1 : at;

      case COMMENT: {
        let end = at;
        while (end < length && text.charCodeAt(end) !== LF && text.charCodeAt(end) !== CR) end++;
        if (end === length) return end;
        this.state = text.charCodeAt(end) === CR ? COMMENT_RETURN : START;
        return end + 1;
      }

      default:
        // COMMENT_RETURN
        this.state = START;
        return code === LF ? at + 1 : at;
    }
  }

  // to the next letter that is not a space, or that ends a field
  skipSpaces(text, at) {
    for (; at < text.length; at++) {
      const code = text.charCodeAt(at);
      if (!isSpace(code) || code === this.delimiter || code === LF || code === CR) break;
    }
    return at;
  }

  // in the quotes
  quoted(text, at) {
    const {quote, escape} = this;
    let end = at;
    for (; end < text.length; end++) {
      const code = text.charCodeAt(end);
      if (code === escape || code === quote) {
        if (end > at) this.parts.push(text.slice(at, end));
        this.keepRest(text, at, end + 1);
        if (code === escape) this.state = ESCAPE;
        else this.close();
        return end + 1;
      }
    }
    this.parts.push(text.slice(at));
    return this.keepRest(text, at, end);
  }

  // for the message, if the quote never ends
  keepRest(text, from, to) {
    const room = MAX_REST - this.rest.length;
    if (room > 0) this.rest += text.slice(from, Math.min(to, from + room));
    return to;
  }

  close() {
    this.endField();
    this.rest = '';
    this.state = CLOSED;
  }

  endField() {
    const {parts, format} = this;
    const value = parts.length === 1 ? parts[0] : parts.join('');
    this.columns.push(format ? format(value) : value);
    this.parts = [];
  }

  // at the letter after a field
  endColumn(text, at, rows) {
    if (text.charCodeAt(at) !== LF && text.charCodeAt(at) !== CR) {
      this.state = DELIMITER;
      return at + 1;
    }
    return this.endRow(text, at, rows);
  }

  endRow(text, at, rows) {
    if (text.charCodeAt(at) === CR) {
      this.state = RETURN;
      return at + 1;
    }
    this.finishRow(rows);
    return at + 1;
  }

  finishRow(rows) {
    const {columns} = this;
    this.columns = [];
    this.parts = [];
    this.state = START;
    this.add(rows, columns);
  }

  // after the last piece
  end(rows) {
    const {state} = this;
    if (state === ESCAPE && this.escape === this.quote) this.close();
    else if (state === QUOTED || state === ESCAPE) {
      const {quote} = this.options;
      throw new Error(`Parse Error: missing closing: '${quote}' in line: at '${inOneLine(quote + this.rest)}'`);
    } else if (state === DELIMITER) this.columns.push('');
    else if (state === PLAIN || state === SPACES) this.endField();

    // nothing, or only spaces or a comment
    if (state === START || state === FIRST || state === COMMENT || state === COMMENT_RETURN) return;
    this.finishRow(rows);
  }
}

module.exports = Rows;
