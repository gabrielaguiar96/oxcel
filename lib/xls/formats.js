// The number formats of an .xls.
//
// ExcelJS drops each `\` of a format when it reads an .xlsx, and then `0 \d\i\a\s` is a date for it.
// So a character with a `\` gets quotes here, which say the same and are never dropped.

// The ones that a file does not have to say. ExcelJS does not know them all, and has two of them wrong
const BUILT_IN = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);("$"#,##0)',
  6: '"$"#,##0_);[Red]("$"#,##0)',
  7: '"$"#,##0.00_);("$"#,##0.00)',
  8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'mm-dd-yy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00 ;(#,##0.00)',
  40: '#,##0.00 ;[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mm:ss.0',
  48: '##0.0E+0',
  49: '@',
};

// The formats 27 to 36 and 50 to 58 are dates that change with the country of the file
const EAST_ASIAN = require('../xlsx/defaultnumformats');

const LANGUAGES = {81: 'ja-jp', 82: 'ko-kr', 86: 'zh-cn', 886: 'zh-tw', 852: 'zh-tw'};

const builtIn = (id, country) => {
  if (BUILT_IN[id]) return BUILT_IN[id];
  if ((id >= 27 && id <= 36) || (id >= 50 && id <= 58)) {
    const language = LANGUAGES[country];
    return language ? EAST_ASIAN[id][language] : 'yyyy-mm-dd';
  }
  return 'General';
};

// The pieces of a format: text in quotes, something in brackets, a character that is only as wide as
// it is or that fills the cell, and each of the others by itself
const PIECES = /"[^"]*"?|\\[^]?|\[[^\]]*\]?|[_*][^]?|general|am\/pm|a\/p|e[+-]|[^]/gi;

// these need no quotes
const PLAIN = /[\s$+\-/():!^&'~{}<>=.,%]/;

const DATE = /^[ymdhs]$/i;
// the years of an emperor and of Buddha, and the days of the week in Asia. Some programs write a
// currency or a unit without quotes, and then these letters are only text
const RARE_DATE = /^[gebna]$/i;
const DIGIT = /^[0#?]$/;

// Gives the format as ExcelJS can keep it, and if a number with it is a date
const parse = text => {
  const pieces = text.match(PIECES) || [];
  // the end of a format that is cut. Excel repairs an .xlsx with it
  if (/^(?:[_*]|\[[^\]]*)$/.test(pieces[pieces.length - 1])) {
    pieces.pop();
    if (pieces[pieces.length - 1] === ';') pieces.pop();
  }
  const sections = [[]];
  pieces.forEach(piece => (piece === ';' ? sections.push([]) : sections[sections.length - 1].push(piece)));

  let isDate = false;
  const parts = sections.map((section, i) => {
    const has = regexp => section.some(piece => regexp.test(piece));
    // the digits after a point may be a part of a second: ss.00
    let isAfterPoint = false;
    const hasDigits = section.some(piece => {
      const isDigit = DIGIT.test(piece);
      isAfterPoint = piece === '.' || (isAfterPoint && isDigit);
      return isDigit && !isAfterPoint;
    });
    const isTime = has(/^\[(h+|m+|s+)\]$/i);
    const isDateHere =
      !hasDigits && (isTime || has(DATE) || has(/^(am\/pm|a\/p)$/i) || (has(RARE_DATE) && !has(/^@$/)));
    if (isDateHere && !i) isDate = true;

    let quoted = '';
    let out = '';
    const flush = () => {
      if (quoted) out += `"${quoted}"`;
      quoted = '';
    };
    section.forEach(piece => {
      const [first, second = ''] = piece;
      if (first === '\\' && !PLAIN.test(second) && second !== '"') {
        quoted += second;
        return;
      }
      if (first === '"' && quoted) {
        quoted += piece.replace(/"/g, '');
        return;
      }
      if (!isDateHere && /^[a-z]$/i.test(piece)) {
        quoted += piece;
        return;
      }
      flush();
      if (first === '\\') out += second === '"' ? piece : second;
      // ExcelJS would take the character for a part of a date
      else if (first === '_' && /[ymdhMsb]/.test(second)) out += '_0';
      // and it does not see that these are one
      else if (isDateHere && /^[YDHS]$/.test(piece)) out += piece.toLowerCase();
      else if (first === '"') out += piece.length > 1 && piece.endsWith('"') ? piece : `${piece}"`;
      else out += piece;
    });
    flush();
    return out;
  });
  return {numFmt: parts.join(';'), isDate};
};

module.exports = {parse, builtIn};
