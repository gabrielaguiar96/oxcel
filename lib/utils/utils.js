const fs = require('fs');

// useful stuff
const inherits = function(cls, superCtor, statics, prototype) {
  // eslint-disable-next-line no-underscore-dangle
  cls.super_ = superCtor;

  if (!prototype) {
    prototype = statics;
    statics = null;
  }

  if (statics) {
    Object.keys(statics).forEach(i => {
      Object.defineProperty(cls, i, Object.getOwnPropertyDescriptor(statics, i));
    });
  }

  const properties = {
    constructor: {
      value: cls,
      enumerable: false,
      writable: false,
      configurable: true,
    },
  };
  if (prototype) {
    Object.keys(prototype).forEach(i => {
      properties[i] = Object.getOwnPropertyDescriptor(prototype, i);
    });
  }

  cls.prototype = Object.create(superCtor.prototype, properties);
};

// eslint-disable-next-line no-control-regex
const xmlDecodeRegex = /[<>&'"\x7F\x00-\x08\x0B-\x0C\x0E-\x1F\uFFFE\uFFFF]/;
// a number format without what is only a text: after a \, _ or *, and all chars inside quotes and []
const withoutTexts = fmt => fmt.replace(/[\\_*][^]?|"[^"]*"?|\[[^\]]*\]?/g, '');

// the number in `000D_`, or -1
const codeAt = (text, at) => {
  if (text.charCodeAt(at + 4) !== 95) return -1;
  let code = 0;
  for (let i = at; i < at + 4; i++) {
    const c = text.charCodeAt(i);
    if (c > 47 && c < 58) code = (code * 16) + (c - 48);
    else if (c > 64 && c < 71) code = (code * 16) + (c - 55);
    else return -1;
  }
  return code;
};

// what `isDayFmt` said last
const lastFormat = {fmt: undefined, isDay: false};

const utils = {
  // the format of a date without one
  DATE_FORMAT: 'mm-dd-yy',
  nop() {},
  promiseImmediate(value) {
    return new Promise(resolve => {
      if (global.setImmediate) {
        setImmediate(() => {
          resolve(value);
        });
      } else {
        // poorman's setImmediate - must wait at least 1ms
        setTimeout(() => {
          resolve(value);
        }, 1);
      }
    });
  },
  inherits,
  // The day 1 of Excel is 1900-01-01, and it has a day 60 that never was. So before that a day is one
  // more than the days since 1899-12-30, which is right for all the others and for a duration. `numFmt`
  // says which of both a number is. Without it, it is a duration
  toNumber(d, date1904, numFmt) {
    const days = utils.dateToExcel(d, date1904);
    return days < 61 ? utils.numberOf(days, date1904, numFmt) : days;
  },
  // For less than 61 days. The day 1 stays: it is what ExcelJS reads for 1900-01-01
  numberOf(days, date1904, numFmt) {
    return days >= 2 && !date1904 && utils.isDayFmt(numFmt) ? days - 1 : days;
  },
  // These two are right for a duration, and for a day from 1900-03-01 on
  dateToExcel(d, date1904) {
    // eslint-disable-next-line no-mixed-operators
    return 25569 + d.getTime() / (24 * 3600 * 1000) - (date1904 ? 1462 : 0);
  },
  excelToDate(v, date1904) {
    // eslint-disable-next-line no-mixed-operators
    const millisecondSinceEpoch = Math.round((v - 25569 + (date1904 ? 1462 : 0)) * 24 * 3600 * 1000);
    return new Date(millisecondSinceEpoch);
  },
  toDate(v, date1904, numFmt) {
    const isOld = v < 60 && v >= 1 && !date1904 && utils.isDayFmt(numFmt);
    return utils.excelToDate(isOld ? v + 1 : v, date1904);
  },
  parsePath(filepath) {
    const last = filepath.lastIndexOf('/');
    return {
      path: filepath.substring(0, last),
      name: filepath.substring(last + 1),
    };
  },
  getRelsPath(filepath) {
    const path = utils.parsePath(filepath);
    return `${path.path}/_rels/${path.name}.rels`;
  },
  xmlEncode(text) {
    const regexResult = xmlDecodeRegex.exec(text);
    if (!regexResult) return text;

    let result = '';
    let escape = '';
    let lastIndex = 0;
    let i = regexResult.index;
    for (; i < text.length; i++) {
      const charCode = text.charCodeAt(i);
      switch (charCode) {
        case 34: // "
          escape = '&quot;';
          break;
        case 38: // &
          escape = '&amp;';
          break;
        case 39: // '
          escape = '&apos;';
          break;
        case 60: // <
          escape = '&lt;';
          break;
        case 62: // >
          escape = '&gt;';
          break;
        case 127:
        case 0xfffe:
        case 0xffff:
          escape = '';
          break;
        default: {
          if (charCode <= 31 && (charCode <= 8 || (charCode >= 11 && charCode !== 13))) {
            escape = '';
            break;
          }
          continue;
        }
      }
      if (lastIndex !== i) result += text.substring(lastIndex, i);
      lastIndex = i + 1;
      if (escape) result += escape;
    }
    if (lastIndex !== i) return result + text.substring(lastIndex, i);
    return result;
  },
  xmlDecode(text) {
    return text.replace(/&([a-z]*);/g, c => {
      switch (c) {
        case '&lt;':
          return '<';
        case '&gt;':
          return '>';
        case '&amp;':
          return '&';
        case '&apos;':
          return '\'';
        case '&quot;':
          return '"';
        default:
          return c;
      }
    });
  },
  // In a <t>, _x000D_ is the character with that number. A text that looks like that needs another
  // escape for its first character
  escapeCodes(text) {
    return text.includes('_x') ? text.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_') : text;
  },
  decodeCodes(text) {
    let at = text.indexOf('_x');
    if (at < 0) return text;
    let result = '';
    let last = 0;
    while (at >= 0) {
      const code = codeAt(text, at + 2);
      if (code < 0) {
        at = text.indexOf('_x', at + 1);
      } else {
        result += text.slice(last, at) + String.fromCharCode(code);
        last = at + 7;
        at = text.indexOf('_x', last);
      }
    }
    return result + text.slice(last);
  },
  validInt(value) {
    const i = parseInt(value, 10);
    return !Number.isNaN(i) ? i : 0;
  },

  isDateFmt(fmt) {
    if (!fmt) {
      return false;
    }

    fmt = withoutTexts(fmt);
    // then check for date formatting chars
    return /[ymdhMsb]/.test(fmt);
  },

  // true if a date with this format is a day, with a year or a month. `[h]:mm` and `d h:mm` are durations
  isDayFmt(fmt) {
    // a column has one format
    if (fmt === lastFormat.fmt) return lastFormat.isDay;
    let isDay = false;
    if (utils.isDateFmt(fmt)) {
      // these are minutes
      const rest = withoutTexts(fmt).replace(/h+[^a-z]*m+/gi, 'h').replace(/m+[^a-z]*s+/gi, 's');
      isDay = /[yeb]|mmm|m[^a-z]*d|d[^a-z]*m/i.test(rest);
    }
    lastFormat.fmt = fmt;
    lastFormat.isDay = isDay;
    return isDay;
  },

  // The value of a cell with t="d": a date in ISO 8601 as UTC, a time as a part of a day, or the
  // text if it is something else
  parseIsoDate(text) {
    text = text.trim();
    const time = /^T?(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?Z?$/.exec(text);
    // eslint-disable-next-line no-mixed-operators
    if (time) return (parseInt(time[1], 10) * 3600 + parseInt(time[2], 10) * 60 + parseFloat(time[3] || '0')) / 86400;
    const date = /^\d{4}-\d\d-\d\d(?:T\d\d:\d\d(?::\d\d(?:\.\d+)?)?(Z|[+-]\d\d:\d\d)?)?$/.exec(text);
    if (date) {
      const value = new Date(text.includes('T') && !date[1] ? `${text}Z` : text);
      if (!Number.isNaN(value.getTime())) return value;
    }
    return /^\d+(\.\d+)?$/.test(text) ? parseFloat(text) : text;
  },

  fs: {
    exists(path) {
      return new Promise(resolve => {
        fs.access(path, fs.constants.F_OK, err => {
          resolve(!err);
        });
      });
    },
  },

  toIsoDateString(dt) {
    return dt.toIsoString().subsstr(0, 10);
  },

  parseBoolean(value) {
    return value === true || value === 'true' || value === 1 || value === '1';
  },

  *range(start, stop, step = 1) {
    const compareOrder = step > 0 ? (a, b) => a < b : (a, b) => a > b;
    for (let value = start; compareOrder(value, stop); value += step) {
      yield value;
    }
  },

  toSortedArray(values) {
    const result = Array.from(values);

    // Note: per default, `Array.prototype.sort()` converts values
    // to strings when comparing. Here, if we have numbers, we use
    // numeric sort.
    if (result.every(item => Number.isFinite(item))) {
      const compareNumbers = (a, b) => a - b;
      return result.sort(compareNumbers);
    }

    return result.sort();
  },

  objectFromProps(props, value = null) {
    // *Note*: Using `reduce` as `Object.fromEntries` requires Node 12+;
    // ExcelJs is >=8.3.0 (as of 2023-10-08).
    // return Object.fromEntries(props.map(property => [property, value]));
    return props.reduce((result, property) => {
      result[property] = value;
      return result;
    }, {});
  },
};

module.exports = utils;
