const _ = require('../../../utils/under-dash');
const defaultNumFormats = require('../../defaultnumformats');

const BaseXform = require('../base-xform');

function hashDefaultFormats() {
  const hash = new Map();
  _.each(defaultNumFormats, (dnf, id) => {
    if (dnf.f) {
      hash.set(dnf.f, parseInt(id, 10));
    }
    // at some point, add the other cultures here...
  });
  return hash;
}
const defaultFmtHash = hashDefaultFormats();

// Excel writes a \ before each character that is a text. Without it, most of them are the same, and
// the format is easier to compare: dd/mm/yyyy, not dd\/mm\/yyyy. A \ before a letter, a digit and the
// like must stay. The point and the comma mean something only next to the digits of a number
const cleanFormat = code => {
  if (!code.includes('\\')) return code;
  const isNumber = /[0#?]/.test(code.replace(/\\[^]|"[^"]*"?|\[[^\]]*\]?/g, ''));
  return code.replace(/"[^"]*"?|\[[^\]]*\]?|\\([^])/g, (match, char) =>
    char && (' -/():+$!^&\'~{}<>='.includes(char) || (!isNumber && '.,'.includes(char))) ? char : match
  );
};

// NumFmt encapsulates translation between number format and xlsx
class NumFmtXform extends BaseXform {
  constructor(id, formatCode) {
    super();

    this.id = id;
    this.formatCode = formatCode;
  }

  get tag() {
    return 'numFmt';
  }

  render(xmlStream, model) {
    xmlStream.leafNode('numFmt', xmlStream.attribute('numFmtId', model.id) + xmlStream.attribute('formatCode', model.formatCode));
  }

  parseOpen(node) {
    switch (node.name) {
      case 'numFmt':
        this.model = {
          id: parseInt(node.attributes.numFmtId, 10),
          formatCode: cleanFormat(node.attributes.formatCode),
        };
        return true;
      default:
        return false;
    }
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

NumFmtXform.getDefaultFmtId = function getDefaultFmtId(formatCode) {
  return defaultFmtHash.get(formatCode);
};

NumFmtXform.getDefaultFmtCode = function getDefaultFmtCode(numFmtId) {
  const formats = defaultNumFormats[numFmtId];
  if (!formats) return undefined;
  if (formats.f || formats.us) return formats.f || formats.us;
  // These depend on the language of Excel, and a file does not say which. So take one of them, without
  // what only Excel in that language knows. For Thai that is the t before a number
  return formats['zh-cn'] ? formats['zh-cn'].replace('上午/下午', 'AM/PM') : formats['th-th'].replace(/^t/, '');
};

module.exports = NumFmtXform;
