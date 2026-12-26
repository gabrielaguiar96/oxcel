// The shared strings that WorkbookReader gives, from the XML or from the strings of an engine
const {TextDecoder} = require('util');
const {SaxesParser} = require('saxes');
const {holder} = require('../../engine/limits');
const Namespaces = require('../../utils/namespaces');
const {decodeCodes, parseBoolean} = require('../../utils/utils');

// Takes XML and gives the strings in it
class StringParser {
  constructor() {
    this.strings = [];
    this.error = null;
    this.reset();
    this.sax = new SaxesParser();
    const names = new Namespaces();
    this.sax.on('error', error => {
      this.error = error;
    });
    this.sax.on('opentag', node => this.open(names.node(node)));
    this.sax.on('text', value => {
      if (!this.isPhonetic) this.text = this.text ? this.text + value : value;
    });
    this.sax.on('closetag', node => this.close(names.node(node)));
  }

  reset() {
    this.text = null;
    this.richText = [];
    this.font = null;
    this.isPhonetic = false;
  }

  parse(xml) {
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

  open({name, attributes, value}) {
    this.root = this.root || name;
    const set = (key, content) => {
      this.font = this.font || {};
      this.font[key] = content;
    };
    // <b/> is the same as <b val="1"/>
    const isOn = attributes.val === undefined || parseBoolean(attributes.val);
    switch (name) {
      case 'b':
        if (isOn) set('bold', true);
        break;
      case 'charset':
        set('charset', parseInt(attributes.charset, 10));
        break;
      case 'color':
        set('color', {});
        if (attributes.rgb) this.font.color.argb = attributes.argb;
        if (attributes.val) this.font.color.argb = attributes.val;
        if (attributes.theme) this.font.color.theme = attributes.theme;
        break;
      case 'family':
        set('family', parseInt(attributes.val, 10));
        break;
      case 'i':
        if (isOn) set('italic', true);
        break;
      case 'outline':
        if (isOn) set('outline', true);
        break;
      case 'rFont':
        set('name', value);
        break;
      case 'r':
        // a text before the first part
        if (this.text && !this.isPhonetic) this.richText.push({font: null, text: this.text});
        this.text = null;
        break;
      case 'rPh':
        this.isPhonetic = true;
        break;
      case 'si':
        this.reset();
        break;
      case 'sz':
        set('size', parseInt(attributes.val, 10));
        break;
      case 't':
        if (!this.isPhonetic) this.text = null;
        break;
      case 'u':
        if (attributes.val !== 'none') set('underline', true);
        break;
      case 'vertAlign':
        set('vertAlign', attributes.val);
        break;
      default:
        break;
    }
  }

  close({name}) {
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
    } else if (name === 'si') {
      this.strings.push(this.richText.length ? {richText: this.richText} : this.text);
      this.reset();
    }
  }
}

// `blocks` is what an engine gives, see engine/types.js. Gives lists of strings, and calls `onProblem` if
// the XML is not whole
module.exports = async function* readStrings(blocks, onProblem) {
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
};
