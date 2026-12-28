/* eslint-disable max-classes-per-file */
// The shared strings that WorkbookReader gives, from the XML or from the strings of an engine
const {TextDecoder} = require('util');
const {SaxParser} = require('../../utils/sax');
const {holder} = require('../../engine/limits');
const Namespaces = require('../../utils/namespaces');
const {decodeCodes} = require('../../utils/utils');
const FontXform = require('../../xlsx/xform/style/font-xform');
const RichTextXform = require('../../xlsx/xform/strings/rich-text-xform');

// Puts together what is in a <si> or in the <is> of a cell: a text, or parts with their fonts
class TextParts {
  constructor() {
    this.fontXform = new FontXform(RichTextXform.FONT_OPTIONS);
    this.reset();
  }

  reset() {
    this.text = null;
    this.richText = [];
    this.font = null;
    this.isPhonetic = false;
    this.isFont = false;
  }

  get value() {
    return this.richText.length ? {richText: this.richText} : this.text;
  }

  addText(value) {
    if (!this.isPhonetic) this.text = this.text ? this.text + value : value;
  }

  open({name, attributes}) {
    if (name === 'rPr') this.isFont = true;
    if (this.isFont) {
      this.fontXform.parseOpen({name, attributes});
      return;
    }
    switch (name) {
      case 'r':
        // a text before the first part
        if (this.text && !this.isPhonetic) this.richText.push({font: null, text: this.text});
        this.text = null;
        break;
      case 'rPh':
        this.isPhonetic = true;
        break;
      case 't':
        if (!this.isPhonetic) this.text = null;
        break;
      default:
        break;
    }
  }

  close({name}) {
    if (this.isFont) {
      this.fontXform.parseClose(name);
      if (name !== 'rPr') return;
      this.isFont = false;
      const {model} = this.fontXform;
      // `none` is true in an `if`, and a stream never gave it
      if (model.underline === 'none') delete model.underline;
      this.font = Object.keys(model).length ? model : null;
      return;
    }
    if (name === 'rPh') {
      this.isPhonetic = false;
    } else if (this.isPhonetic) {
      // how to say the text, not the text
    } else if (name === 't') {
      if (this.text) this.text = decodeCodes(this.text);
    } else if (name === 'r') {
      this.richText.push({font: this.font, text: this.text});
      this.font = null;
      this.text = null;
    }
  }
}

// Takes XML and gives the strings in it
class StringParser {
  constructor() {
    this.strings = [];
    this.error = null;
    this.parts = new TextParts();
    this.sax = new SaxParser();
    const names = new Namespaces();
    this.names = names;
    this.sax.on('error', error => {
      this.error = error;
    });
    this.sax.on('opentag', node => this.open(names.node(node)));
    const onText = value => this.parts.addText(value);
    this.sax.on('text', onText);
    this.sax.on('cdata', onText);
    this.sax.on('closetag', node => this.close(names.node(node)));
  }

  parse(xml) {
    this.names.look(xml);
    this.sax.write(xml);
    if (this.error) throw this.error;
    const {strings} = this;
    this.strings = [];
    return strings;
  }

  // What is wrong with the end of the XML, or undefined
  problem() {
    if (!this.root) return 'is empty';
    if (this.root !== 'sst') return 'has something else in it';
    this.sax.close();
    return this.error ? 'ends too early' : undefined;
  }

  open(node) {
    this.root = this.root || node.name;
    if (node.name === 'si') this.parts.reset();
    else this.parts.open(node);
  }

  close(node) {
    if (node.name === 'si') {
      this.strings.push(this.parts.value);
      this.parts.reset();
    } else {
      this.parts.close(node);
    }
  }
}

// `blocks` is what an engine gives, see engine/types.js. Gives lists of strings, and calls `onProblem` if
// the XML is not whole
async function* readStrings(blocks, onProblem) {
  const parser = new StringParser();
  const decoder = new TextDecoder();
  const hold = holder();
  const parse = bytes => {
    const strings = parser.parse(decoder.decode(bytes, {stream: true}));
    hold(bytes.length, strings.length > 0);
    return strings;
  };
  for await (const {before, strings, xml, after} of blocks) {
    if (before) parse(before);
    if (strings) {
      const list = new Array(strings.length);
      for (let i = 0; i < list.length; i++) list[i] = strings.get(i) || null;
      // the ones with something more than a text
      const special = xml.length ? new StringParser().parse(`<all>${xml.map(({text}) => text).join('')}`) : [];
      special.forEach((value, i) => {
        list[xml[i].index] = value;
      });
      yield list;
    }
    if (after) yield parse(after);
  }
  const problem = parser.problem();
  if (problem) onProblem(problem);
}

module.exports = {readStrings, TextParts};
