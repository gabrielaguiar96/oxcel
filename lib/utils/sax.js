// Reads XML, whole or in pieces that are cut anywhere, and calls a handler for each thing in it:
//   const parser = new SaxParser({xmlns: true});
//   parser.on('opentag', node => ...).on('error', error => ...);
//   parser.write('<a><b').write('/></a>').close();
// The events are xmldecl, doctype, processinginstruction, comment, opentag, closetag, text, cdata and error. A node is
// {name, attributes: {name: value}, isSelfClosing}. With `xmlns` it has {prefix, local, uri} too, and the attributes
// are {name, prefix, local, value, uri}. Without a handler for errors, each one is thrown.
//
// ExcelJS used saxes 5.0.1 (https://github.com/lddubeau/saxes) for this. Users see the errors, and with a handler the
// parser goes on after one, so the events, the errors with their places, and what comes after each error are the same
// as there. The steps of this parser and their messages follow those of saxes:
//
//   Copyright (c) Louis-Dominique Dubeau, Isaac Z. Schlueter and Contributors
//
//   Permission to use, copy, modify, and/or distribute this software for any purpose with or without fee is hereby
//   granted, provided that the above copyright notice and this permission notice appear in all copies.
//
//   THE SOFTWARE IS PROVIDED "AS IS" AND THE AUTHOR DISCLAIMS ALL WARRANTIES WITH REGARD TO THIS SOFTWARE INCLUDING ALL
//   IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS. IN NO EVENT SHALL THE AUTHOR BE LIABLE FOR ANY SPECIAL, DIRECT,
//   INDIRECT, OR CONSEQUENTIAL DAMAGES OR ANY DAMAGES WHATSOEVER RESULTING FROM LOSS OF USE, DATA OR PROFITS, WHETHER IN
//   AN ACTION OF CONTRACT, NEGLIGENCE OR OTHER TORTIOUS ACTION, ARISING OUT OF OR IN CONNECTION WITH THE USE OR
//   PERFORMANCE OF THIS SOFTWARE.
//
// Nothing of a DOCTYPE is used: an entity that it declares is an error, like any other that XML does not have.

// what `next` gives at the end of a piece, and for a line break that is not a \n in the text
const END = -1;
const BREAK = -2;

const TAB = 9;
const NL = 10;
const CR = 13;
const SPACE = 32;
const BANG = 33; // !
const DOUBLE = 34; // "
const AMP = 38; // &
const SINGLE = 39; // '
const MINUS = 45; // -
const SLASH = 47; // /
const COLON = 58; // :
const LESS = 60; // <
const EQUAL = 61; // =
const GREATER = 62; // >
const QUESTION = 63; // ?
const CLOSE = 93; // ]
// two more line breaks of XML 1.1
const NEL = 0x85;
const LS = 0x2028;
const BOM = 0xfeff;

// `a + b`, but if `a` is empty it is the same `b`. For Bun '' + b is one more object, and there is one for each cell
const join = (a, b) => (a ? a + b : b);

const isSpace = c => c === SPACE || c === NL || c === CR || c === TAB;
const isQuote = c => c === DOUBLE || c === SINGLE;
const charOf = c => String.fromCodePoint(c);

// 1 for the characters that a name starts with, 2 for the others that it can have
const NAME = new Uint8Array(128);
[...'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ_:'].forEach(char => (NAME[char.charCodeAt(0)] = 1));
[...'0123456789-.'].forEach(char => (NAME[char.charCodeAt(0)] = 2));
// the same for the ones that are not ASCII, from and to
const STARTS = [
  [0xc0, 0xd6],
  [0xd8, 0xf6],
  [0xf8, 0x2ff],
  [0x370, 0x37d],
  [0x37f, 0x1fff],
  [0x200c, 0x200d],
  [0x2070, 0x218f],
  [0x2c00, 0x2fef],
  [0x3001, 0xd7ff],
  [0xf900, 0xfdcf],
  [0xfdf0, 0xfffd],
  [0x10000, 0xeffff],
];
const OTHERS = [
  [0xb7, 0xb7],
  [0x300, 0x36f],
  [0x203f, 0x2040],
];
const isIn = (ranges, c) => ranges.some(([from, to]) => c >= from && c <= to);
// also for END and BREAK, that are less than 0
const isNameStart = c => (c < 128 ? NAME[c] === 1 : isIn(STARTS, c));
const isNamePart = c => (c < 128 ? NAME[c] > 0 : isIn(STARTS, c) || isIn(OTHERS, c));
const isLocalPart = c => c !== COLON && isNamePart(c);

const isName = (text, isPart) => {
  for (let i = 0; i < text.length; i++) {
    const c = text.codePointAt(i);
    if (!(i ? isPart(c) : isPart(c) && isNameStart(c))) return false;
    if (c > 0xffff) i++;
  }
  return true;
};

// The number from a place of a text to its end, or -1 if there is something else. All that is too big for a character
// gives the same one
const numberOf = (text, from, base) => {
  if (from === text.length) return -1;
  let number = 0;
  for (let i = from; i < text.length; i++) {
    const digit = '0123456789abcdef'.indexOf(text[i].toLowerCase());
    if (digit < 0 || digit >= base) return -1;
    number = Math.min((number * base) + digit, 0x110000);
  }
  return number;
};

const ENTITIES = new Map(Object.entries({amp: '&', gt: '>', lt: '<', quot: '"', apos: '\''}));

// Where `_skip` stops, for the characters of ASCII: 1 for what `_next` has to look at, and 2 for these ones. `rest` finds
// the same, and what comes after them, in less time if it is far away
const stopsAt = chars => {
  const stops = new Uint8Array(128).fill(1, 0, SPACE);
  stops[TAB] = stops[NL] = 0;
  [...chars].forEach(char => (stops[char.charCodeAt(0)] = 2));
  const codes = Array.from(stops, (stop, c) => (stop ? `\\x${c.toString(16).padStart(2, '0')}` : ''));
  stops.rest = new RegExp(`[${codes.join('')}\\ud800-\\uffff]`, 'g');
  return stops;
};
const IN_TEXT = stopsAt('<&>');
const IN_VALUE = {[DOUBLE]: stopsAt('"&<\n\t'), [SINGLE]: stopsAt('\'&<\n\t')};
const IN_BARE_VALUE = stopsAt(' \n\t>&<');
const IN_QUOTES = {[DOUBLE]: stopsAt('"'), [SINGLE]: stopsAt('\'')};
const IN_REFERENCE = stopsAt(';');
const IN_COMMENT = stopsAt('-');
const IN_CDATA = stopsAt(']');
const IN_INSTRUCTION = stopsAt('?');
const IN_DOCTYPE = stopsAt('"\'[>');
const IN_DTD = stopsAt('"\'<]');
const IN_DECLARED_NAME = stopsAt('=? \n\t');
const IN_DECLARED_VALUE = {[DOUBLE]: stopsAt('"?'), [SINGLE]: stopsAt('\'?'), [SPACE]: stopsAt(' ?')};

const XML_SPACE = 'http://www.w3.org/XML/1998/namespace';
const XMLNS_SPACE = 'http://www.w3.org/2000/xmlns/';
const SPACES = new Map([['xml', XML_SPACE], ['xmlns', XMLNS_SPACE]]);

// An object without the names that all objects have, like `constructor`. V8 finds the values of one that a class makes
// much faster than those of Object.create(null)
function Attributes() {}
Attributes.prototype = Object.create(null);

// from here on it takes less time to ask for the next one than to look at each character
const LONG = 64;
const NEAR = 32;

// what may come after <!
const BANGS = ['--', '[CDATA[', 'DOCTYPE'];

// the property of each event
const HANDLERS = {
  xmldecl: 'onxmldecl',
  doctype: 'ondoctype',
  processinginstruction: 'onprocessinginstruction',
  comment: 'oncomment',
  opentag: 'onopentag',
  closetag: 'onclosetag',
  text: 'ontext',
  cdata: 'oncdata',
  error: 'onerror',
};
const VERSION = ['version'];

// how many steps `_readSome` makes
const SOME = 64;

class SaxParser {
  constructor({xmlns = false} = {}) {
    this.xmlns = xmlns;
    this.onxmldecl = undefined;
    this.ondoctype = undefined;
    this.onprocessinginstruction = undefined;
    this.oncomment = undefined;
    this.onopentag = undefined;
    this.onclosetag = undefined;
    this.ontext = undefined;
    this.oncdata = undefined;
    this.onerror = undefined;
    // for the names of instructions and of entities. With namespaces they cannot have a colon
    this.isPart = xmlns ? isLocalPart : isNamePart;
    this._reset();
  }

  _reset() {
    // the piece that is read now, how much there was before it, and where the next character is
    this.chunk = '';
    this.before = 0;
    this.i = 0;
    // where the last character is that `next` gave
    this.last = 0;
    // a \r or half a character at the end of a piece: it says something only with the next one
    this.carried = '';
    // of the place `counted` in the piece. See `_count`
    this.line = 1;
    this.column = 0;
    this.counted = 0;
    // the method that reads what comes now
    this.step = this._begin;
    // what there is of the thing that is read now
    this.text = '';
    this.name = '';
    this.target = '';
    this.entity = '';
    this.bang = '';
    this.quote = 0;
    // the step after an entity
    this.back = undefined;
    // what stopped `_until`
    this.stop = END;
    // how many ] there are at the end of the text of the last piece, up to 2
    this.brackets = 0;
    this.tag = undefined;
    // the attributes of `tag` that have a name twice, or all of them if there are namespaces
    this.pending = [];
    this.open = [];
    // The namespace of each prefix that `tag` or an element around it declares. `hidden` has what each one was before
    // `tag`, as prefix, uri, prefix, uri..., and `allHidden` has the same for each open element
    this.uris = new Map();
    this.hidden = undefined;
    this.allHidden = [];
    // some names have characters that are not ASCII
    this.hasOddNames = false;
    this.hasRoot = false;
    this.isRootClosed = false;
    this.hasTextBefore = false;
    this.hasTextAfter = false;
    this.hasDoctype = false;
    this.mayDeclare = true;
    this.expected = VERSION;
    this.declaration = undefined;
    this._setVersion('1.0');
  }

  // `handler` gets the events with this name. There is one for each name
  on(name, handler) {
    this[HANDLERS[name]] = handler;
    return this;
  }

  // how much of the XML the handler that runs now has seen
  get position() {
    return this.before + this.i;
  }

  write(chunk) {
    let text = this.carried + chunk;
    this.carried = '';
    const last = text ? text.charCodeAt(text.length - 1) : 0;
    if (last === CR || (last >= 0xd800 && last <= 0xdbff)) {
      this.carried = text[text.length - 1];
      text = text.slice(0, -1);
    }
    this._read(text);
    return this;
  }

  // Says what is missing. The parser is new again after it
  close() {
    const {carried} = this;
    if (carried) {
      this.carried = '';
      this._read(carried);
    }
    if (!this.hasRoot) this._fail('document must contain a root element.');
    while (this.open.length) this._fail(`unclosed tag: ${this.open.pop().name}`);
    if (this.step !== this._begin && this.step !== this._content) this._fail('unexpected end.');
    if (this.text && this.ontext) this.ontext(this.text);
    this._reset();
    return this;
  }

  _read(chunk) {
    // there is still an old one if a handler has thrown an error
    this._dropChunk();
    this.chunk = chunk;
    while (this.i < chunk.length) this._readSome();
    this._dropChunk();
  }

  // The parser may be there for long after its last piece, which may be a whole sheet
  _dropChunk() {
    const {length} = this.chunk;
    this._count(length);
    this.before += length;
    this.chunk = '';
    this.i = 0;
    this.counted = 0;
  }

  // For a long loop V8 makes fast code while it runs, and then again for the next call. See fast-sax.js
  _readSome() {
    const {length} = this.chunk;
    for (let n = 0; n < SOME && this.i < length; n++) this.step();
  }

  _setVersion(version) {
    this.is11 = version !== '1.0';
    // the characters after this one need more than a look
    this.lastPlain = this.is11 ? 0x7e : 0xd7ff;
  }

  // Moves `line` and `column` to a place in the piece. Only errors need them, so this is not done for each character.
  // `_next` counts what is more than one unit, or a line break that is not \n
  _count(to) {
    const {chunk, counted} = this;
    if (to - counted > LONG) {
      const text = chunk.slice(counted, to);
      const last = text.lastIndexOf('\n');
      if (last >= 0) {
        for (let at = text.indexOf('\n'); at >= 0; at = text.indexOf('\n', at + 1)) this.line++;
        this.column = 0;
      }
      this.column += text.length - last - 1;
    } else {
      for (let at = counted; at < to; at++) {
        this.column++;
        if (chunk.charCodeAt(at) === NL) this._countBreak();
      }
    }
    if (to > counted) this.counted = to;
  }

  _countBreak() {
    this.line++;
    this.column = 0;
  }

  // One character that starts at `last`. False if it was read before
  _countOne() {
    if (this.last < this.counted) return false;
    this._count(this.last);
    this.column++;
    this.counted = this.i;
    return true;
  }

  _fail(message) {
    this._count(Math.min(this.i, this.chunk.length));
    const error = new Error(`${this.line}:${this.column}: ${message}`);
    if (!this.onerror) throw error;
    this.onerror(error);
  }

  // ---------------------------------------------------------------------------
  // Characters

  // The next one, or END or BREAK
  _next() {
    const {chunk, i, is11} = this;
    this.last = i;
    this.i = i + 1;
    if (i >= chunk.length) return END;
    const c = chunk.charCodeAt(i);
    if (c >= SPACE && c <= this.lastPlain) return c;
    if (c === NL || c === TAB) return c;
    if (c === CR) {
      const after = chunk.charCodeAt(i + 1);
      if (after === NL || (is11 && after === NEL)) this.i = i + 2;
      if (this._countOne()) this._countBreak();
      return BREAK;
    }
    if (c >= 0xd800 && c <= 0xdbff) {
      this.i = i + 2;
      this._countOne();
      const code = 0x10000 + ((c - 0xd800) * 0x400) + (chunk.charCodeAt(i + 1) - 0xdc00);
      if (code > 0x10ffff) this._fail('disallowed character.');
      return code;
    }
    if (is11 && (c === NEL || c === LS)) {
      if (this._countOne()) this._countBreak();
      return BREAK;
    }
    if (c < 0xa0 || (c > 0xdbff && c < 0xe000) || c > 0xfffd) this._fail('disallowed character.');
    return c;
  }

  // the same with a \n for each line break
  _nextChar() {
    const c = this._next();
    return c === BREAK ? NL : c;
  }

  _unread() {
    this.i = this.last;
  }

  // the first one that is no space, or END
  _skipSpaces() {
    let c = this._nextChar();
    while (isSpace(c)) c = this._nextChar();
    return c;
  }

  // goes to the next character that is not plain, or that is one of `stops`
  _skip(stops) {
    const {chunk, lastPlain, i} = this;
    // after the end charCodeAt gives NaN, and then V8 takes all the characters for numbers that are not whole
    const {length} = chunk;
    const near = this.is11 ? length : Math.min(length, i + NEAR);
    let at = i;
    for (; at < near; at++) {
      const c = chunk.charCodeAt(at);
      if (c > lastPlain || (c < 128 && stops[c] !== 0)) break;
    }
    if (at === near && at < length) {
      const {rest} = stops;
      rest.lastIndex = at;
      at = rest.test(chunk) ? rest.lastIndex - 1 : length;
    }
    this.i = at;
  }

  // The text before one of `stops`, or what there is of it. `stop` is the one, or END
  _until(stops) {
    const {chunk} = this;
    let text = '';
    let start = this.i;
    for (;;) {
      this._skip(stops);
      const c = this._next();
      const char = c === BREAK ? NL : c;
      if (char === END || (char < 128 && stops[char] === 2)) {
        this.stop = char;
        return join(text, chunk.slice(start, this.last));
      }
      if (c === BREAK) {
        text += `${chunk.slice(start, this.last)}\n`;
        start = this.i;
      }
    }
  }

  // Adds to `name` what comes, and gives the first character that no name can have, or END
  _readName() {
    const {chunk} = this;
    const {length} = chunk;
    const start = this.i;
    let c;
    do {
      let at = this.i;
      for (; at < length; at++) {
        c = chunk.charCodeAt(at);
        if (c > 127 || NAME[c] === 0) break;
      }
      this.i = at;
      c = this._nextChar();
      if (c >= 128) this.hasOddNames = true;
    } while (c >= 128 && isNamePart(c));
    this.name = join(this.name, chunk.slice(start, this.last));
    return c;
  }

  // ---------------------------------------------------------------------------
  // The steps. Each one is called with one character or more in the piece, and comes back at its end: the next piece
  // goes on in the same step

  _begin() {
    if (this.chunk.charCodeAt(0) === BOM) this.i = 1;
    this.step = this._beforeRoot;
  }

  _beforeRoot() {
    const from = this.i;
    const c = this._skipSpaces();
    // the declaration is only for the very start
    if (this.last !== from) this.mayDeclare = false;
    if (c === LESS) {
      this.step = this._afterLess;
    } else if (c !== END) {
      this._unread();
      this.step = this._content;
      this.mayDeclare = false;
    }
  }

  // between the tags
  _content() {
    if (this.open.length) this._textInRoot();
    else this._textOutside();
  }

  _textInRoot() {
    const {chunk} = this;
    let start = this.i;
    // no ]]> starts before this
    let from = start;
    for (;;) {
      this._skip(IN_TEXT);
      const c = this._next();
      if (c === LESS || c === AMP) {
        this.brackets = 0;
        this._endOfText(c, start);
        if (this.i < chunk.length) this.step();
        return;
      }
      if (c === END) {
        this.brackets = this._bracketsBefore(chunk.length, from);
        this._endOfText(c, start);
        return;
      }
      if (c === GREATER && this._bracketsBefore(this.last, from) === 2) {
        this._fail('the string "]]>" is disallowed in char data.');
      } else if (c === BREAK) {
        if (this.ontext) this.text += `${chunk.slice(start, this.last)}\n`;
        start = this.i;
      }
      from = this.i;
      this.brackets = 0;
    }
  }

  // up to 2
  _bracketsBefore(at, from) {
    let count = 0;
    while (count < 2 && at - count > from && this.chunk.charCodeAt(at - count - 1) === CLOSE) count++;
    return at - count === from ? Math.min(2, count + this.brackets) : count;
  }

  // what comes after a text, or END if there may be more of it
  _endOfText(c, start) {
    const {ontext} = this;
    if (ontext) {
      const text = join(this.text, this.chunk.slice(start, this.last));
      this.text = '';
      if (c !== LESS) this.text = text;
      else if (text) ontext(text);
    }
    if (c === LESS) {
      this.step = this._afterLess;
    } else if (c === AMP) {
      this.step = this._reference;
      this.back = this._content;
    }
  }

  // only spaces are right here
  _textOutside() {
    const {chunk} = this;
    let start = this.i;
    let isText = false;
    let c = this._next();
    while (c !== LESS && c !== AMP && c !== END) {
      if (c === BREAK) {
        if (this.ontext) this.text += `${chunk.slice(start, this.last)}\n`;
        start = this.i;
      } else if (!isSpace(c)) {
        isText = true;
      }
      c = this._next();
    }
    this._endOfText(c, start);
    if (isText || c === AMP) this._failOutside();
  }

  // once before the root and once after it
  _failOutside() {
    if (!this.hasRoot && !this.hasTextBefore) {
      this._fail('text data outside of root node.');
      this.hasTextBefore = true;
    }
    if (this.isRootClosed && !this.hasTextAfter) {
      this._fail('text data outside of root node.');
      this.hasTextAfter = true;
    }
  }

  // &
  _reference() {
    this.entity += this._until(IN_REFERENCE);
    if (this.stop === END) return;
    const {entity} = this;
    this.entity = '';
    this.step = this.back;
    const value = this._valueOf(entity);
    if (this.back !== this._content || this.ontext) this.text += value;
  }

  _valueOf(entity) {
    if (!entity) {
      this._fail('empty entity name.');
    } else if (entity[0] !== '#') {
      const value = ENTITIES.get(entity);
      if (value !== undefined) return value;
      this._fail(isName(entity, this.isPart) ? 'undefined entity.' : 'disallowed character in entity name.');
    } else {
      const c = entity[1] === 'x' ? numberOf(entity, 2, 16) : numberOf(entity, 1, 10);
      const isKnown = c < SPACE ? c === TAB || c === NL || c === CR || (this.is11 && c > 0) : c < 0xd800;
      if (isKnown || (c >= 0xe000 && c <= 0xfffd) || (c >= 0x10000 && c <= 0x10ffff)) return charOf(c);
      this._fail('malformed character entity.');
    }
    return `&${entity};`;
  }

  _afterLess() {
    const c = this._next();
    this.mayDeclare = this.mayDeclare && c === QUESTION;
    if (isNameStart(c)) {
      this._unread();
      this.step = this._tagName;
      this._tagName();
    } else if (c === SLASH) {
      this.step = this._closingName;
      if (this.i < this.chunk.length) this._closingName();
    } else if (c === BANG) {
      this.step = this._afterBang;
      this.bang = '';
    } else if (c === QUESTION) {
      this.step = this._targetStart;
    } else {
      this._fail('disallowed character in tag name');
      this.step = this._content;
    }
  }

  // <!
  _afterBang() {
    const {chunk, i, bang} = this;
    const start = bang ? undefined : BANGS.find(one => chunk.startsWith(one, i));
    if (start) {
      this.bang = start;
      this.i += start.length;
    } else {
      this.bang += charOf(this._nextChar());
    }
    switch (this.bang) {
      case '[CDATA[':
        this._failOutside();
        this.step = this._cdata;
        break;
      case '--':
        this.step = this._comment;
        break;
      case 'DOCTYPE':
        if (this.hasDoctype || this.hasRoot) this._fail('inappropriately located doctype declaration.');
        this.step = this._doctype;
        break;
      default:
        // all of the above are shorter, or as long
        if (this.bang.length >= 7) this._fail('incorrect syntax.');
    }
  }

  // ---------------------------------------------------------------------------
  // Comments, CDATA and instructions

  _comment() {
    this.text = join(this.text, this._until(IN_COMMENT));
    if (this.stop === MINUS) this.step = this._commentMinus;
  }

  _commentMinus() {
    const c = this._nextChar();
    if (c === MINUS) {
      this.step = this._commentEnd;
      this._emitText(this.oncomment);
    } else {
      this.text += `-${charOf(c)}`;
      this.step = this._comment;
    }
  }

  _commentEnd() {
    const c = this._nextChar();
    if (c === GREATER) {
      this.step = this._content;
    } else {
      this._fail('malformed comment.');
      this.text += `--${charOf(c)}`;
      this.step = this._comment;
    }
  }

  _emitText(handler) {
    if (handler) handler(this.text);
    this.text = '';
  }

  _cdata() {
    this.text = join(this.text, this._until(IN_CDATA));
    if (this.stop === CLOSE) this.step = this._cdataBracket;
  }

  _cdataBracket() {
    const c = this._nextChar();
    if (c === CLOSE) {
      this.step = this._cdataBrackets;
    } else {
      this.text += `]${charOf(c)}`;
      this.step = this._cdata;
    }
  }

  _cdataBrackets() {
    const c = this._nextChar();
    if (c === GREATER) {
      this._emitText(this.oncdata);
      this.step = this._content;
    } else if (c === CLOSE) {
      this.text += ']';
    } else {
      this.text += `]]${charOf(c)}`;
      this.step = this._cdata;
    }
  }

  // <?
  _targetStart() {
    const c = this._nextChar();
    if (c === QUESTION || isSpace(c)) {
      this._fail('processing instruction without a target.');
      this.step = c === QUESTION ? this._instructionEnd : this._instruction;
      return;
    }
    if (!isNameStart(c) || !this.isPart(c)) this._fail('disallowed character in processing instruction name.');
    this.target += charOf(c);
    this.step = this._targetRest;
  }

  _targetRest() {
    const start = this.i;
    let c = this._nextChar();
    while (this.isPart(c)) c = this._nextChar();
    this.target += this.chunk.slice(start, this.last);
    if (c === END) return;
    if (c !== QUESTION && !isSpace(c)) {
      this._fail('disallowed character in processing instruction name.');
      this.target += charOf(c);
    } else if (this.target !== 'xml') {
      this.step = c === QUESTION ? this._instructionEnd : this._instruction;
    } else {
      this.declaration = this.declaration || {version: undefined, encoding: undefined, standalone: undefined};
      if (!this.mayDeclare) this._fail('an XML declaration must be at the start of the document.');
      this.step = c === QUESTION ? this._declarationEnd : this._declaredNameStart;
    }
  }

  _instruction() {
    if (this.text) {
      this.text = join(this.text, this._until(IN_INSTRUCTION));
      if (this.stop === QUESTION) this.step = this._instructionEnd;
      return;
    }
    const c = this._nextChar();
    if (c === QUESTION) this.step = this._instructionEnd;
    else if (!isSpace(c)) this.text = charOf(c);
  }

  _instructionEnd() {
    const c = this._nextChar();
    if (c === GREATER) {
      const {target, text} = this;
      if (target.toLowerCase() === 'xml') {
        this._fail('the XML declaration must appear at the start of the document.');
      }
      if (this.onprocessinginstruction) this.onprocessinginstruction({target, body: text});
      this.target = this.text = '';
      this.step = this._content;
    } else if (c === QUESTION) {
      this.text += '?';
    } else {
      this.text += `?${charOf(c)}`;
      this.step = this._instruction;
    }
    this.mayDeclare = false;
  }

  // ---------------------------------------------------------------------------
  // <?xml version="1.0"?>

  _declaredNameStart() {
    const c = this._skipSpaces();
    if (c === QUESTION) {
      this.step = this._declarationEnd;
    } else if (c !== END) {
      this.step = this._declaredName;
      this.name = charOf(c);
    }
  }

  _incomplete() {
    this.step = this._declarationEnd;
    this._fail('XML declaration is incomplete.');
  }

  _declaredName() {
    this.text = join(this.text, this._until(IN_DECLARED_NAME));
    const {stop, expected} = this;
    if (stop === END) return;
    this.name += this.text;
    this.text = '';
    if (stop === QUESTION) {
      this._incomplete();
      return;
    }
    // it has one character or more
    if (!expected.includes(this.name)) {
      if (this.name.length === 1) this._fail(`expected the name ${expected[0]}.`);
      else this._fail(`expected one of ${expected.join(', ')}`);
    }
    this.step = stop === EQUAL ? this._declaredValueStart : this._declaredEqual;
  }

  _declaredEqual() {
    const c = this._nextChar();
    if (c === QUESTION) {
      this._incomplete();
    } else if (!isSpace(c)) {
      if (c !== EQUAL) this._fail('value required.');
      this.step = this._declaredValueStart;
    }
  }

  _declaredValueStart() {
    const c = this._nextChar();
    if (c === QUESTION) {
      this._incomplete();
    } else if (!isSpace(c)) {
      if (!isQuote(c)) this._fail('value must be quoted.');
      this.quote = isQuote(c) ? c : SPACE;
      this.step = this._declaredValue;
    }
  }

  _declaredValue() {
    this.text = join(this.text, this._until(IN_DECLARED_VALUE[this.quote]));
    if (this.stop === END) return;
    const {name, text, declaration} = this;
    this.text = '';
    if (this.stop === QUESTION) {
      this._incomplete();
      return;
    }
    if (name === 'version') {
      this.expected = ['encoding', 'standalone'];
      declaration.version = text;
      if (/^1\.[0-9]+$/.test(text)) this._setVersion(text);
      else this._fail('version number must match /^1\\.[0-9]+$/.');
    } else if (name === 'encoding') {
      if (!/^[A-Za-z][A-Za-z0-9._-]*$/.test(text)) {
        this._fail('encoding value must match /^[A-Za-z0-9][A-Za-z0-9._-]*$/.');
      }
      this.expected = ['standalone'];
      declaration.encoding = text;
    } else if (name === 'standalone') {
      if (text !== 'yes' && text !== 'no') this._fail('standalone value must match "yes" or "no".');
      this.expected = [];
      declaration.standalone = text;
    }
    this.name = '';
    this.step = this._afterDeclaredValue;
  }

  _afterDeclaredValue() {
    const c = this._nextChar();
    if (c === QUESTION) {
      this.step = this._declarationEnd;
      return;
    }
    if (!isSpace(c)) {
      this._fail('whitespace required.');
      this._unread();
    }
    this.step = this._declaredNameStart;
  }

  _declarationEnd() {
    if (this._nextChar() === GREATER) {
      if (this.name !== 'version' && this.expected.includes('version')) {
        this._fail('XML declaration must contain a version.');
      }
      if (this.onxmldecl) this.onxmldecl(this.declaration);
      this.name = this.target = this.text = '';
      this.step = this._content;
    } else {
      this._fail('The character ? is disallowed anywhere in XML declarations.');
    }
    this.mayDeclare = false;
  }

  // ---------------------------------------------------------------------------
  // <!DOCTYPE. All of it is one text, and only its end matters: a > in quotes or in [] is not the end

  _doctype() {
    this.text = join(this.text, this._until(IN_DOCTYPE));
    const {stop} = this;
    if (stop === GREATER) {
      this._emitText(this.ondoctype);
      this.hasDoctype = true;
      this.step = this._content;
    } else if (stop !== END) {
      this.text += charOf(stop);
      this._quoteOr(stop, this._dtd, this._doctype);
    }
  }

  // after a quote it reads up to the next one, and then goes on with `back`
  _quoteOr(c, step, back) {
    this.step = isQuote(c) ? this._dtdQuoted : step;
    this.quote = c;
    this.back = back;
  }

  _dtdQuoted() {
    this.text = join(this.text, this._until(IN_QUOTES[this.quote]));
    if (this.stop === END) return;
    this.text += charOf(this.stop);
    this.step = this.back;
  }

  // in the []
  _dtd() {
    this.text = join(this.text, this._until(IN_DTD));
    const {stop} = this;
    if (stop === END) return;
    this.text += charOf(stop);
    this._quoteOr(stop, stop === LESS ? this._dtdLess : this._doctype, this._dtd);
  }

  // one character of the text
  _nextOfDtd() {
    const c = this._nextChar();
    this.text += charOf(c);
    return c;
  }

  _dtdLess() {
    const c = this._nextOfDtd();
    this.step = this._dtd;
    if (c === BANG) this.step = this._dtdBang;
    else if (c === QUESTION) this.step = this._dtdInstruction;
  }

  _dtdBang() {
    this.step = this._nextOfDtd() === MINUS ? this._dtdBangMinus : this._dtd;
  }

  _dtdBangMinus() {
    this.step = this._nextOfDtd() === MINUS ? this._dtdComment : this._dtd;
  }

  _dtdComment() {
    this.text = join(this.text, this._until(IN_COMMENT));
    if (this.stop === END) return;
    this.text += '-';
    this.step = this._dtdCommentMinus;
  }

  _dtdCommentMinus() {
    this.step = this._nextOfDtd() === MINUS ? this._dtdCommentEnd : this._dtdComment;
  }

  _dtdCommentEnd() {
    this.step = this._dtd;
    if (this._nextOfDtd() === GREATER) return;
    this._fail('malformed comment.');
    this.step = this._dtdComment;
  }

  _dtdInstruction() {
    this.text = join(this.text, this._until(IN_INSTRUCTION));
    if (this.stop === END) return;
    this.text += '?';
    this.step = this._dtdInstructionEnd;
  }

  _dtdInstructionEnd() {
    if (this._nextOfDtd() === GREATER) this.step = this._dtd;
  }

  // ---------------------------------------------------------------------------
  // Tags

  _tagName() {
    const c = this._readName();
    if (c === END) return;
    this.tag = this.xmlns
      ? {name: this.name, attributes: new Attributes(), prefix: '', local: '', uri: '', isSelfClosing: false}
      : {name: this.name, attributes: new Attributes(), isSelfClosing: false};
    this.name = '';
    this.hasRoot = true;
    if (this.isRootClosed) this._fail('documents may contain only one root.');
    if (c === GREATER) {
      this._openTag();
    } else if (c === SLASH) {
      this.step = this._afterSlash;
    } else {
      if (!isSpace(c)) this._fail('disallowed character in tag name.');
      this.step = this._inTag;
      if (this.i < this.chunk.length) this._inTag();
    }
  }

  // the / of <a/>
  _afterSlash() {
    if (this._next() === GREATER) {
      this._openTag(true);
    } else {
      this._fail('forward-slash in opening tag not followed by >.');
      this.step = this._inTag;
    }
  }

  _inTag() {
    const c = this._skipSpaces();
    if (isNameStart(c)) {
      this._unread();
      this.step = this._attributeName;
      this._attributeName();
    } else if (c === GREATER) {
      this._openTag();
    } else if (c === SLASH) {
      this.step = this._afterSlash;
    } else if (c !== END) {
      this._fail('disallowed character in attribute name.');
    }
  }

  _attributeName() {
    const c = this._readName();
    if (c === EQUAL) {
      this.step = this._valueStart;
      if (this.i < this.chunk.length) this._valueStart();
    } else if (isSpace(c)) {
      this.step = this._afterAttributeName;
    } else if (c === GREATER) {
      this._fail('attribute without value.');
      this._addAttribute(this.name, this.name);
      this.name = this.text = '';
      this._openTag();
    } else if (c !== END) {
      this._fail('disallowed character in attribute name.');
    }
  }

  _afterAttributeName() {
    const c = this._skipSpaces();
    if (c === END) return;
    if (c === EQUAL) {
      this.step = this._valueStart;
      return;
    }
    this._fail('attribute without value.');
    this.text = this.name = '';
    if (c === GREATER) {
      this._openTag();
    } else if (isNameStart(c)) {
      this._unread();
      this.step = this._attributeName;
    } else {
      this._fail('disallowed character in attribute name.');
      this.step = this._inTag;
    }
  }

  _valueStart() {
    const c = this._nextChar();
    if (isQuote(c)) {
      this.quote = c;
      this.step = this._value;
      this._value();
    } else if (!isSpace(c)) {
      this._fail('unquoted attribute value.');
      this.step = this._bareValue;
      this._unread();
    }
  }

  _value() {
    const {chunk, quote} = this;
    const stops = IN_VALUE[quote];
    let start = this.i;
    for (;;) {
      this._skip(stops);
      const c = this._next();
      if (c === quote) {
        this._addAttribute(this.name, join(this.text, chunk.slice(start, this.last)));
        this.name = this.text = '';
        this.step = this._afterValue;
        return;
      }
      if (c === NL || c === BREAK || c === TAB) {
        this.text += `${chunk.slice(start, this.last)} `;
        start = this.i;
      } else if (c === AMP || c === LESS || c === END) {
        this.text += chunk.slice(start, this.last);
        if (c === AMP) {
          this.step = this._reference;
          this.back = this._value;
        } else if (c === LESS) {
          this._fail('disallowed character.');
        }
        return;
      }
    }
  }

  _afterValue() {
    const c = this._nextChar();
    if (isSpace(c)) {
      this.step = this._inTag;
      if (this.i < this.chunk.length) this._inTag();
    } else if (c === GREATER) {
      this._openTag();
    } else if (c === SLASH) {
      this.step = this._afterSlash;
    } else if (isNameStart(c)) {
      this._fail('no whitespace between attributes.');
      this._unread();
      this.step = this._attributeName;
    } else {
      this._fail('disallowed character in attribute name.');
    }
  }

  // one without quotes, which is an error already
  _bareValue() {
    this.text = join(this.text, this._until(IN_BARE_VALUE));
    const {stop} = this;
    if (stop === AMP) {
      this.step = this._reference;
      this.back = this._bareValue;
    } else if (stop === LESS) {
      this._fail('disallowed character.');
    } else if (stop !== END) {
      if (this.text.includes(']]>')) this._fail('the string "]]>" is disallowed in char data.');
      this._addAttribute(this.name, this.text);
      this.name = this.text = '';
      if (stop === GREATER) this._openTag();
      else this.step = this._inTag;
    }
  }

  _addAttribute(name, value) {
    if (this.xmlns) {
      const {prefix, local} = this._split(name);
      this.pending.push({name, prefix, local, value, uri: ''});
      if (prefix === 'xmlns') this._declare(local, value.trim());
      else if (name === 'xmlns') this._declare('', value.trim());
      return;
    }
    const {attributes} = this.tag;
    if (attributes[name] !== undefined) this.pending.push(name);
    attributes[name] = value;
  }

  _openTag(isSelfClosing = false) {
    const {tag, open, onopentag, onclosetag} = this;
    if (this.xmlns) this._findSpaces(tag);
    else if (this.pending.length) this._failTwice();
    tag.isSelfClosing = isSelfClosing;
    if (onopentag) onopentag(tag);
    if (!isSelfClosing) {
      open.push(tag);
      if (this.xmlns) this.allHidden.push(this.hidden);
    } else {
      if (onclosetag) onclosetag(tag);
      if (!open.length) this.isRootClosed = true;
      this._restore(this.hidden);
    }
    this.hidden = undefined;
    this.step = this._content;
    this.name = '';
  }

  _failTwice() {
    const names = this.pending;
    this.pending = [];
    names.forEach(name => this._fail(`duplicate attribute: ${name}.`));
  }

  // </
  _closingName() {
    const {chunk, i, open} = this;
    if (open.length && !this.name && !this.hasOddNames) {
      // the usual one
      const {name} = open[open.length - 1];
      const end = i + name.length;
      if (end < chunk.length && chunk.charCodeAt(end) === GREATER && chunk.slice(i, end) === name) {
        this.i = end + 1;
        this.name = name;
        this._closeTag();
        return;
      }
    }
    const c = this._readName();
    if (c === GREATER) this._closeTag();
    else if (isSpace(c)) this.step = this._afterClosingName;
    else if (c !== END) this._fail('disallowed character in closing tag.');
  }

  _afterClosingName() {
    const c = this._skipSpaces();
    if (c === GREATER) this._closeTag();
    else if (c !== END) this._fail('disallowed character in closing tag.');
  }

  // closes the elements in it too, if they are open
  _closeTag() {
    const {name, open, onclosetag} = this;
    this.step = this._content;
    this.name = '';
    if (!name) {
      this._fail('weird empty close tag.');
      this.text += '</>';
      return;
    }
    while (open.length) {
      const tag = open.pop();
      if (this.xmlns) this._restore(this.allHidden.pop());
      if (onclosetag) onclosetag(tag);
      if (tag.name === name) {
        if (!open.length) this.isRootClosed = true;
        return;
      }
      this._fail('unexpected close tag.');
    }
    this._fail(`unmatched closing tag: ${name}.`);
    this.text += `</${name}>`;
  }

  // ---------------------------------------------------------------------------
  // Namespaces

  _split(name) {
    const colon = name.indexOf(':');
    if (colon < 0) return {prefix: '', local: name};
    const prefix = name.slice(0, colon);
    const local = name.slice(colon + 1);
    if (!prefix || !local || local.includes(':')) this._fail(`malformed name: ${name}.`);
    return {prefix, local};
  }

  // the prefixes are again what they were before an element
  _restore(hidden = []) {
    for (let i = hidden.length - 2; i >= 0; i -= 2) {
      if (hidden[i + 1] === undefined) this.uris.delete(hidden[i]);
      else this.uris.set(hidden[i], hidden[i + 1]);
    }
  }

  _declare(prefix, uri) {
    if (prefix && !uri && !this.is11) this._fail('invalid attempt to undefine prefix in XML 1.0');
    if (!this.hidden) this.hidden = [];
    this.hidden.push(prefix, this.uris.get(prefix));
    this.uris.set(prefix, uri);
    if (prefix === 'xml' && uri !== XML_SPACE) this._fail(`xml prefix must be bound to ${XML_SPACE}.`);
    if (prefix === 'xmlns' && uri !== XMLNS_SPACE) this._fail(`xmlns prefix must be bound to ${XMLNS_SPACE}.`);
    if (!prefix && (uri === XMLNS_SPACE || uri === XML_SPACE)) {
      this._fail(`the default namespace may not be set to ${uri}.`);
    } else if (uri === XMLNS_SPACE) {
      this._fail(`may not assign a prefix (even "xmlns") to the URI ${XMLNS_SPACE}.`);
    } else if (uri === XML_SPACE && prefix !== 'xml') {
      this._fail('may not assign the xml namespace to another prefix.');
    }
  }

  _uriOf(prefix) {
    const uri = this.uris.get(prefix);
    return uri === undefined ? SPACES.get(prefix) : uri;
  }

  _findSpaces(tag) {
    const {prefix, local} = this._split(tag.name);
    tag.prefix = prefix;
    tag.local = local;
    tag.uri = this._uriOf(prefix) || '';
    if (prefix === 'xmlns') this._fail('tags may not have "xmlns" as prefix.');
    if (prefix && !tag.uri) {
      this._fail(`unbound namespace prefix: ${JSON.stringify(prefix)}.`);
      tag.uri = prefix;
    }
    const {pending} = this;
    if (!pending.length) return;
    this.pending = [];
    const {attributes} = tag;
    // two prefixes may be for the same namespace
    const seen = new Set();
    pending.forEach(attribute => {
      const {name} = attribute;
      let full = name;
      if (attribute.prefix) {
        let uri = this._uriOf(attribute.prefix);
        if (uri === undefined) {
          this._fail(`unbound namespace prefix: ${JSON.stringify(attribute.prefix)}.`);
          uri = attribute.prefix;
        }
        attribute.uri = uri;
        full = `{${uri}}${attribute.local}`;
      } else if (name === 'xmlns') {
        attribute.uri = XMLNS_SPACE;
      }
      if (seen.has(full)) this._fail(`duplicate attribute: ${full}.`);
      seen.add(full);
      attributes[name] = attribute;
    });
  }
}

module.exports = {SaxParser};
