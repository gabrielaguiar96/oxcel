// The texts: xl/sharedStrings.bin and the comments
const {eachRecord} = require('./records');
const {rangeOf} = require('./formula');
const {fontXml} = require('./styles');
const {element, textElement, HEAD, MAIN} = require('./xml');

const STRING_ITEM = 19;
const AUTHOR = 632;
const BEGIN_COMMENT = 635;
const COMMENT_TEXT = 637;

const PHONETIC_TYPES = ['halfwidthKatakana', undefined, 'Hiragana', 'noConversion'];
const ALIGNMENTS = ['noControl', undefined, 'center', 'distributed'];
const phoneticXml = ({fontId, type, alignment}) =>
  element('phoneticPr', {
    fontId,
    type: PHONETIC_TYPES[type],
    alignment: ALIGNMENTS[alignment],
  });

// What is in <si>, <is> or <text>. MS-XLSB 2.5.122
const richXml = (fields, fonts, runXmls) => {
  const flags = fields.u8();
  const text = fields.text();
  if (!flags) return textElement('t', text);
  const list = [];
  if (flags & 1) {
    const runs = Array.from({length: fields.count(4)}, () => ({
      at: fields.u16(),
      font: fields.u16(),
    }));
    // what comes before the first one has the font of the cell
    if (runs.length && runs[0].at > 0)
      list.push(element('r', undefined, textElement('t', text.slice(0, runs[0].at))));
    runs.forEach(({at, font}, i) => {
      const piece = text.slice(at, i + 1 < runs.length ? runs[i + 1].at : undefined);
      if (!piece) return;
      if (runXmls[font] === undefined)
        runXmls[font] = fonts[font] ? fontXml(fonts[font], true) : '';
      list.push(element('r', undefined, runXmls[font], textElement('t', piece)));
    });
  }
  if (!list.length) list.push(textElement('t', text));
  if (flags & 2) {
    const sound = fields.text();
    const runs = Array.from({length: fields.count(6)}, () => [
      fields.u16(),
      fields.u16(),
      fields.u16(),
    ]);
    runs.forEach(([first, from, size], i) => {
      const piece = sound.slice(first, i + 1 < runs.length ? runs[i + 1][0] : undefined);
      list.push(element('rPh', {sb: from, eb: from + size}, textElement('t', piece)));
    });
    // The font and the rest are there once, and not in each run as in MS-XLSB 2.5.105
    const [fontId, more] = [fields.u16(), fields.u16()];
    list.push(phoneticXml({fontId, type: more & 3, alignment: (more >> 2) & 3}));
  }
  return list.join('');
};

const readStrings = (bytes, fonts) => {
  const list = [];
  const runXmls = [];
  eachRecord(bytes, (type, fields) => {
    if (type === STRING_ITEM) list.push(`<si>${richXml(fields, fonts, runXmls)}</si>`);
  });
  return `${HEAD}<sst xmlns="${MAIN}" uniqueCount="${list.length}">${list.join('')}</sst>`;
};

const readComments = (bytes, fonts) => {
  const authors = [];
  const comments = [];
  const runXmls = [];
  eachRecord(bytes, (type, fields) => {
    if (type === AUTHOR) {
      authors.push(textElement('author', fields.text()));
    } else if (type === BEGIN_COMMENT) {
      const authorId = fields.u32();
      const ref = rangeOf(fields.range());
      const guid = fields.left >= 16 ? fields.guid() : undefined;
      comments.push({
        attributes: {
          ref,
          authorId,
          guid: /[^{}0-]/.test(guid) ? guid : undefined,
        },
        text: '',
      });
    } else if (type === COMMENT_TEXT && comments.length) {
      comments[comments.length - 1].text = richXml(fields, fonts, runXmls);
    }
  });
  return (
    HEAD +
    element(
      'comments',
      {xmlns: MAIN},
      element('authors', undefined, authors),
      element(
        'commentList',
        undefined,
        comments.map(({attributes, text}) =>
          element('comment', attributes, element('text', undefined, text))
        )
      )
    )
  );
};

module.exports = {readStrings, readComments, richXml, phoneticXml};
