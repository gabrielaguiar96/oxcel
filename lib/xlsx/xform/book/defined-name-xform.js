const BaseXform = require('../base-xform');
const lazy = require('../../../utils/lazy')({
  colCache: () => require('../../../utils/col-cache'),
});

// what else a name can have
const ATTRIBUTES = [
  'comment',
  'customMenu',
  'description',
  'function',
  'functionGroupId',
  'help',
  'hidden',
  'publishToServer',
  'shortcutKey',
  'statusBar',
  'vbProcedure',
  'workbookParameter',
  'xlm',
];
const MACRO_SHEET = /^(?:'((?:[^']|'')+)'|([^'!]+))!/;
const MACRO_ATTRIBUTES = ['function', 'vbProcedure', 'xlm'];

// a cell or a range that a splice can move, and a comma or the end
const SHEET = '(?:\'(?:[^\']|\'\')+\'|[^\'"(),!+\\-*/^&=<>{}\\s:[\\]]+)!';
const CELL = '[$][A-Z]{1,3}[$]\\d{1,7}';
const RANGE = new RegExp(`(?:${SHEET})?${CELL}(?::${CELL})?(?:,|$)`, 'y');

// Without the links to other files, a file with an [1] is a damaged file for Excel
const OTHER_FILE = /(?:^|[^\w.\]])\[\d+\][^[\]]*!/;

class DefinedNamesXform extends BaseXform {
  // with `keepFormula`, the model has the text of a name that is not a list of ranges
  constructor({keepFormula} = {}) {
    super();
    this.keepFormula = keepFormula;
  }

  render(xmlStream, model) {
    // <definedNames>
    //   <definedName name="name">name.ranges.join(',')</definedName>
    //   <definedName name="_xlnm.Print_Area" localSheetId="0">name.ranges.join(',')</definedName>
    // </definedNames>
    xmlStream.openNode('definedName', {
      name: model.name,
      localSheetId: model.localSheetId,
      ...model.attributes,
    });
    xmlStream.writeText(model.formula || model.ranges.join(','));
    xmlStream.closeNode();
  }

  parseOpen(node) {
    switch (node.name) {
      case 'definedName':
        this._parsedName = node.attributes.name;
        this._parsedLocalSheetId = node.attributes.localSheetId;
        this._parsedAttributes = node.attributes;
        this._parsedText = [];
        return true;
      default:
        return false;
    }
  }

  parseText(text) {
    this._parsedText.push(text);
  }

  parseClose() {
    const text = this._parsedText.join('');
    this.model = {
      name: this._parsedName,
      ranges: extractRanges(text),
    };
    if (this.keepFormula) this._addFormula(text);
    if (this._parsedLocalSheetId !== undefined) {
      this.model.localSheetId = parseInt(this._parsedLocalSheetId, 10);
    }
    return false;
  }

  _addFormula(text) {
    const {model, _parsedAttributes: all} = this;
    if (OTHER_FILE.test(text) || !isListOfRanges(text)) {
      model.formula = text;
    }
    const names = ATTRIBUTES.filter(name => all[name] !== undefined);
    if (names.length) {
      model.attributes = {};
      names.forEach(name => {
        model.attributes[name] = all[name];
      });
    }
  }
}

// a name that needs a link to another file
DefinedNamesXform.isOfOtherFile = ({formula}) => !!formula && OTHER_FILE.test(formula);

// a name that needs the macros of the file
DefinedNamesXform.isMacro = ({attributes}) => !!attributes && MACRO_ATTRIBUTES.some(name => isTrue(attributes[name]));

// the sheet of a name for an Excel 4 macro, or undefined
DefinedNamesXform.macroSheetOf = ({formula, ranges, attributes}) => {
  if (!attributes || !isTrue(attributes.xlm)) return undefined;
  const [, quoted, plain] = MACRO_SHEET.exec(formula || ranges[0]) || [];
  return quoted ? quoted.replace(/''/g, '\'') : plain;
};

function isTrue(value) {
  return value === '1' || value === 'true';
}

function isListOfRanges(text) {
  RANGE.lastIndex = 0;
  while (RANGE.test(text)) {
    if (RANGE.lastIndex === text.length) return !text.endsWith(',');
  }
  return !text;
}

function isValidRange(range) {
  try {
    lazy.colCache.decodeEx(range);
    return true;
  } catch (err) {
    return false;
  }
}

function extractRanges(parsedText) {
  const ranges = [];
  let quotesOpened = false;
  let last = '';
  parsedText.split(',').forEach(item => {
    if (!item) {
      return;
    }
    const quotes = (item.match(/'/g) || []).length;

    if (!quotes) {
      if (quotesOpened) {
        last += `${item},`;
      } else if (isValidRange(item)) {
        ranges.push(item);
      }
      return;
    }
    const quotesEven = quotes % 2 === 0;

    if (!quotesOpened && quotesEven && isValidRange(item)) {
      ranges.push(item);
    } else if (quotesOpened && !quotesEven) {
      quotesOpened = false;
      if (isValidRange(last + item)) {
        ranges.push(last + item);
      }
      last = '';
    } else {
      quotesOpened = true;
      last += `${item},`;
    }
  });
  return ranges;
}

module.exports = DefinedNamesXform;
