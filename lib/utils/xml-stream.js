const utils = require('./utils');

// constants
const OPEN_ANGLE = '<';
const CLOSE_ANGLE = '>';
const OPEN_ANGLE_SLASH = '</';
const CLOSE_SLASH_ANGLE = '/>';

const WHITE_SPACE = /[\t\n\r]/g;
// what is not the same in the file: most values have nothing of it
// eslint-disable-next-line no-control-regex
const SPECIAL = /["&'<>\u0000-\u001f\u007f\ufffe\uffff]/;

const encode = text => (SPECIAL.test(text) ? utils.xmlEncode(text) : text);

function attribute(name, value) {
  let text = value;
  if (typeof value !== 'number') {
    text = value.toString();
    // without this, who reads the file gets spaces
    if (SPECIAL.test(text)) text = utils.xmlEncode(text).replace(WHITE_SPACE, c => `&#${c.charCodeAt(0)};`);
  }
  return ` ${name}="${text}"`;
}

// a text is one that this has made before: many files of a workbook start with the same attributes
function toText(attributes) {
  if (typeof attributes === 'string') return attributes;
  let text = '';
  if (attributes) {
    const names = Object.keys(attributes);
    for (let i = 0; i < names.length; i++) {
      const value = attributes[names[i]];
      if (value !== undefined) text += attribute(names[i], value);
    }
  }
  return text;
}

// The pieces go to a text that is not long, and then that one to a list. To join a list with all the pieces takes
// longer in Node.js, and one text for all of them takes longer in Bun
const PART = 400;

// The same text in one piece. Bun keeps all the pieces of a text made with + until somebody needs its characters, and
// thousands of small texts have hundreds of thousands of pieces for the garbage collector. This is for a text that is
// done: for each part of it, Node.js would only make one more copy. The answer has to be of use: if not, the compiler
// of Bun does not look at the character
const flat = text => (text.charCodeAt(0) >= 0 ? text : '');

class XmlStream {
  constructor() {
    this._parts = [];
    this._part = '';
    this._stack = [];
    this._rollbacks = [];
  }

  get tos() {
    return this._stack.length ? this._stack[this._stack.length - 1] : undefined;
  }

  get cursor() {
    // handy way to track whether anything has been added
    return this._parts.reduce((length, part) => length + part.length, this._part.length);
  }

  // For the attributes of `openNode` and `leafNode` as one text, and the pieces of `writeXml`. A sheet can have thousands
  // of the same node, and an object for each one has to be made, and then its names
  attribute(name, value) {
    return value === undefined ? '' : attribute(name, value);
  }

  toText(attributes) {
    return toText(attributes);
  }

  encode(text) {
    return encode(text.toString());
  }

  _write(text) {
    this._part += text;
    if (this._part.length > PART) {
      this._parts.push(this._part);
      this._part = '';
    }
  }

  openXml(docAttributes) {
    // <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    this._write(docAttributes === XmlStream.StdDocAttributes ? STANDARD : `<?xml${toText(docAttributes)}?>\n`);
  }

  openNode(name, attributes) {
    const start = this.open && this._stack.length ? CLOSE_ANGLE + OPEN_ANGLE : OPEN_ANGLE;
    this._stack.push(name);

    // start streaming node
    this._write(start + name + toText(attributes));
    this.leaf = true;
    this.open = true;
  }

  addAttribute(name, value) {
    if (!this.open) {
      throw new Error('Cannot write attributes to node if it is not open');
    }
    if (value !== undefined) {
      this._write(attribute(name, value));
    }
  }

  addAttributes(attrs) {
    if (!this.open) {
      throw new Error('Cannot write attributes to node if it is not open');
    }
    this._write(toText(attrs));
  }

  writeText(text) {
    this.writeXml(encode(text.toString()));
  }

  writeXml(xml) {
    if (this.open) {
      this._write(CLOSE_ANGLE);
      this.open = false;
    }
    this.leaf = false;
    this._write(xml);
  }

  closeNode() {
    const node = this._stack.pop();
    this._write(this.leaf ? CLOSE_SLASH_ANGLE : OPEN_ANGLE_SLASH + node + CLOSE_ANGLE);
    this.open = false;
    this.leaf = false;
  }

  leafNode(name, attributes, text) {
    const start = this.open && this._stack.length ? CLOSE_ANGLE + OPEN_ANGLE : OPEN_ANGLE;
    // zeros need to be written
    const end =
      text === undefined ? CLOSE_SLASH_ANGLE : `>${encode(text.toString())}${OPEN_ANGLE_SLASH}${name}${CLOSE_ANGLE}`;
    this._write(start + name + toText(attributes) + end);
    this.open = false;
    this.leaf = false;
  }

  closeAll() {
    while (this._stack.length) {
      this.closeNode();
    }
  }

  addRollback() {
    this._rollbacks.push({
      parts: this._parts.length,
      part: this._part,
      stack: this._stack.length,
      leaf: this.leaf,
      open: this.open,
    });
    return this.cursor;
  }

  commit() {
    this._rollbacks.pop();
  }

  rollback() {
    const r = this._rollbacks.pop();
    this._parts.length = r.parts;
    this._part = r.part;
    if (this._stack.length > r.stack) {
      this._stack.splice(r.stack, this._stack.length - r.stack);
    }
    this.leaf = r.leaf;
    this.open = r.open;
  }

  // as a new one
  clear() {
    if (this._parts.length) this._parts = [];
    if (this._rollbacks.length) this._rollbacks = [];
    this._part = '';
    this.open = false;
    this.leaf = false;
  }

  get xml() {
    this.closeAll();
    // with the last part in the list, the text is in one piece already, and not made two times
    return this._parts.length ? this._parts.concat(this._part).join('') : flat(this._part);
  }
}

XmlStream.attribute = attribute;
XmlStream.toText = toText;
XmlStream.flat = flat;

XmlStream.StdDocAttributes = {
  version: '1.0',
  encoding: 'UTF-8',
  standalone: 'yes',
};
const STANDARD = `<?xml${toText(XmlStream.StdDocAttributes)}?>\n`;

module.exports = XmlStream;
