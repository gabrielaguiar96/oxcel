// The texts of a workbook as those of an .ods
const {element, xmlEncode} = require('./xml');

const LINE = /\r\n|\r|\n/;

// The program that reads the file takes many spaces for one, and those at the ends for none
const spacesOf = count => element('text:s', {'text:c': count > 1 ? count : undefined});
const encodeText = text => {
  const encoded = xmlEncode(text);
  if (!/^ | $| {2}|\t/.test(encoded)) return encoded;
  return encoded.replace(/^ +| +$| {2,}|\t/g, found =>
    found === '\t' ? '<text:tab/>' : spacesOf(found.length)
  );
};

const lineOf = (pieces, link) => {
  const text = pieces
    .map(({text: own, style}) => {
      const encoded = encodeText(own);
      return style ? element('text:span', {'text:style-name': style}, encoded) : encoded;
    })
    .join('');
  return element('text:p', undefined, link && text ? element('text:a', link, text) : text);
};

// `runs` are [{text, style}], and `link` the attributes of a link. A line is a paragraph
const paragraphs = (runs, link) => {
  // almost all of them
  if (runs.length === 1 && !LINE.test(runs[0].text)) {
    const [{text, style}] = runs;
    return style || link || !text ? lineOf(runs, link) : `<text:p>${encodeText(text)}</text:p>`;
  }
  const lines = [[]];
  runs.forEach(({text, style}) => {
    `${text}`.split(LINE).forEach((own, i) => {
      if (i) lines.push([]);
      if (own) lines[lines.length - 1].push({text: own, style});
    });
  });
  return lines.map(line => lineOf(line, link)).join('');
};

const plain = text => paragraphs([{text: `${text}`}]);

module.exports = {paragraphs, plain, encodeText};
