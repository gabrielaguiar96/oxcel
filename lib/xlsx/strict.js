// "Strict Open XML", a form of the format that Excel can write too. It has other names for the namespaces and
// for the types of the rels, and a percentage is 40% and not 40000. All the rest is the same, so here a part
// becomes an ordinary one and nobody else has to know.
const STRICT = 'http://purl.oclc.org/ooxml/';
const USUAL = 'http://schemas.openxmlformats.org/';
const DRAWINGS = `${USUAL}drawingml/`;
const CHART = `${DRAWINGS}2006/chart`;

// bytes of a part with shapes or charts, where the percentages are. Other parts may be longer than a string can be
const MAX_TEXT = 256 * 1024 * 1024;
const MAX_NAME = 300;

const OTHERS = {extendedProperties: 'extended-properties', customProperties: 'custom-properties'};

// http://purl.oclc.org/ooxml/drawingml/main => http://schemas.openxmlformats.org/drawingml/2006/main
const nameOf = strict => {
  const [kind, ...rest] = strict.slice(STRICT.length).split('/');
  return `${USUAL}${[kind, '2006', ...rest.map(name => OTHERS[name] || name)].join('/')}`;
};

const QUOTES = [0x22, 0x27];

// the same bytes if there is no such name
const withNames = bytes => {
  const pieces = [];
  let done = 0;
  for (let at = bytes.indexOf(STRICT); at >= 0; at = bytes.indexOf(STRICT, at + STRICT.length)) {
    const quote = bytes[at - 1];
    // all of the value of an attribute, and not a text about it
    const end = QUOTES.includes(quote) ? bytes.subarray(at, at + MAX_NAME).indexOf(quote) : -1;
    if (end > 0) {
      pieces.push(bytes.subarray(done, at), Buffer.from(nameOf(bytes.toString('utf8', at, at + end))));
      done = at + end;
    }
  }
  return done ? Buffer.concat([...pieces, bytes.subarray(done)]) : bytes;
};

// an element that has attributes, and its prefix
const TAG = /<([\w.-]+:)?[\w.-]+\s(?:[^<>"']|"[^"<]*"|'[^'<]*')*>/g;
const PERCENTAGE = /(=\s*["'])([-+]?\d+(?:\.\d+)?)%(?=["'])/g;

// A chart counts them in whole ones, and all others in thousandths
const withPercentages = text => {
  const charts = new Set();
  const space = /\sxmlns(?::([\w.-]+))?\s*=\s*["']([^"']*)["']/g;
  for (let match = space.exec(text); match; match = space.exec(text)) {
    if (match[2] === CHART) charts.add(match[1] ? `${match[1]}:` : '');
  }
  return text.replace(TAG, (tag, prefix = '') => {
    if (!tag.includes('%')) return tag;
    const numberOf = value => (charts.has(prefix) ? +value : Math.round(value * 1000));
    return tag.replace(PERCENTAGE, (_all, start, value) => start + numberOf(value));
  });
};

const isXml = name => /\.(?:xml|rels|vml)$/i.test(name);

const toUsual = (data, isBook) => {
  const bytes = Buffer.isBuffer(data) ? data : Buffer.from(data);
  const usual = withNames(bytes);
  if (usual === bytes) return data;
  if (isBook) {
    return Buffer.from(
      usual
        .toString()
        .replace(/<(?:[\w.-]+:)?workbook\s[^>]*>/, tag => tag.replace(/\sconformance\s*=\s*(["'])strict\1/, ''))
        // it is about dates that are texts, and only a strict file has it
        .replace(/<(?:[\w.-]+:)?workbookPr\s[^>]*>/, tag => tag.replace(/\sdateCompatibility\s*=\s*(["'])\w*\1/, ''))
    );
  }
  if (usual.length > MAX_TEXT || !usual.includes(DRAWINGS) || !usual.includes('%')) return usual;
  return Buffer.from(withPercentages(usual.toString()));
};

module.exports = {nameOf, isXml, toUsual};
