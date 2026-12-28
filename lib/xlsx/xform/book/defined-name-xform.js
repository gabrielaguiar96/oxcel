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

// one cell or one range, as most names are. Three letters can be a column that is too far
const PLACE = /^(?:[^'"(),!+\-*/^&=<>{}\s:[\]]+!)?[$][A-Z]{1,2}[$]\d{1,7}(?::[$][A-Z]{1,2}[$]\d{1,7})?$/;

// Without the links to other files, a file with an [1] is a damaged file for Excel. [0]!name
// is one of this file
const OTHER_FILE = /(?:^|[^\w.\]])\[(?!0\]!)\d+\][^[\]]*!/;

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
    const isPlace = PLACE.test(text);
    this.model = {
      name: this._parsedName,
      ranges: isPlace ? [text] : extractRanges(text),
    };
    if (this.keepFormula) this._addMore(isPlace ? undefined : text);
    if (this._parsedLocalSheetId !== undefined) {
      this.model.localSheetId = parseInt(this._parsedLocalSheetId, 10);
    }
    return false;
  }

  _addMore(text) {
    const {model, _parsedAttributes: all} = this;
    if (text !== undefined && (OTHER_FILE.test(text) || !isListOfRanges(text))) {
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

// A name with a function of Excel 4 macros, like GET.CELL(...). It is no macro, but Excel does not open an
// .xlsx with one
const MACRO_FUNCTIONS = [
  'ABSREF ACTIVE\\.CELL CALLER DEREF DIRECTORY DOCUMENTS EVALUATE EXEC FILES GET\\.[A-Z.]+ LINKS NAMES REFTEXT RELREF',
  'SELECTION TEXTREF WINDOWS',
];
const MACRO_FUNCTION = new RegExp(`(?<![\\w.!])(?:${MACRO_FUNCTIONS.join(' ').replace(/ /g, '|')})\\(`, 'i');
DefinedNamesXform.hasMacroFunction = ({formula}) =>
  !!formula && formula.includes('(') && MACRO_FUNCTION.test(formula.replace(/"[^"]*"|'[^']*'/g, ''));

// the sheet of a name for an Excel 4 macro, or undefined
DefinedNamesXform.macroSheetOf = ({formula, ranges, attributes}) => {
  if (!attributes || !isTrue(attributes.xlm)) return undefined;
  const [, quoted, plain] = MACRO_SHEET.exec(formula || ranges[0]) || [];
  return quoted ? quoted.replace(/''/g, '\'') : plain;
};

// The sheets of this workbook that a formula names, in small letters. Each word is read once
const WORDS = /"[^"]*"?|(\[[^\]]*\]?)|'((?:[^']|'')*)'?(!)?|([^\s'"(),!+\-*/^&=<>{}[\]]+)(!)?/g;
const CELL_NAME = /^\$?[A-Z]{1,3}\$?\d+$/i;

DefinedNamesXform.sheetsOf = text => {
  const names = new Set();
  // where a link to another workbook ends
  let other = -1;
  for (const {0: {length}, 1: book, 2: quoted, 3: isQuotedSheet, 4: plain, 5: isSheet, index} of text.matchAll(WORDS)) {
    if (book) other = index + length;
    if (index === other) continue;
    if (isQuotedSheet && !quoted.includes('[')) {
      quoted.split(':').forEach(name => names.add(name.replace(/''/g, '\'').toLowerCase()));
    } else if (isSheet && !plain.startsWith('#')) {
      // First:Last!A1 has two sheets, and A1:Last!B2 one
      plain.split(':').forEach(name => name && !CELL_NAME.test(name) && names.add(name.toLowerCase()));
    }
  }
  return [...names];
};

// The words of a formula that can be a name of the workbook or of its sheet, in small letters
DefinedNamesXform.wordsOf = text => {
  const names = new Set();
  // where a link to another workbook, or the name of a sheet, ends
  let other = -1;
  for (const {0: {length}, 1: book, 3: isQuotedSheet, 4: plain, 5: isSheet, index} of text.matchAll(WORDS)) {
    if (book || isQuotedSheet || isSheet) other = index + length;
    else if (index !== other && plain) {
      // Rate% or First:Last
      plain.split(/[%:#@]/).forEach(name => name && !CELL_NAME.test(name) && names.add(name.toLowerCase()));
    }
  }
  return [...names];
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
