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

// A date of a file has a number with parts of a millisecond at times, as =NOW() gives, and a Date has no
// place for them. This keeps it with the date, and is here once there is such a date. It counts as long as
// nobody changes the date
let DateSerial;
const MS_PER_DAY = 24 * 3600 * 1000;
const LAST_MS = 8.64e15;
// 1970-01-01 as the number of a cell
const EPOCH = 25569;
const EPOCH_1904 = 25569 - 1462;
// If `v` is not `serial`, the number of a whole millisecond. Many programs write another last digit, or only
// 15 digits as Excel shows them, and that says nothing
const isOther = (v, serial) => {
  const gap = Math.abs(serial - v);
  const size = Math.abs(v);
  // more than half of the last of the 15 digits of any number of this size: no need to count them
  if (gap > 5.1e-15 * size) return true;
  if (gap <= Number.EPSILON * size) return false;
  // the first digit is in the ten thousands in the days from 1927 to 2173
  const unit = size >= 1e4 && size < 1e5 ? 1e4 : 10 ** Math.floor(Math.log10(size));
  // the gap of a number that is no date at all is NaN
  return !(gap <= 5.1e-15 * unit) && !Number.isNaN(v);
};

// `date` is the one of the number `v`, that may be other than that of its whole millisecond. For few dates, so it is not
// a part of excelToDate: a small function is fast sooner
const withSerial = (date, v, epoch, ms, isUsual, gap) => {
  const exact = ((epoch * MS_PER_DAY) + ms) / MS_PER_DAY;
  // and this is more than the last of 15 digits
  if (!isUsual || gap <= 6e-7 * v) {
    const isWhole = exact === v || (Math.abs(v) < 1e7 && !isOther(v, exact));
    if (isWhole && Math.abs(ms) <= LAST_MS) return date;
  }
  if (!DateSerial) DateSerial = require('./date-serial');
  const steps = (v - exact) * DateSerial.STEPS;
  const whole = steps | 0; // eslint-disable-line no-bitwise
  if (isUsual && whole === steps) {
    DateSerial.keepSteps(date, whole, ms | 0, DateSerial.hoursOf(ms)); // eslint-disable-line no-bitwise
  } else {
    DateSerial.keep(date, v, Math.abs(ms) > LAST_MS ? NaN : ms);
  }
  return date;
};

// the number in `000D_`, or -1. Excel reads small letters too
const codeAt = (text, at) => {
  if (text.charCodeAt(at + 4) !== 95) return -1;
  let code = 0;
  for (let i = at; i < at + 4; i++) {
    const c = text.charCodeAt(i);
    if (c > 47 && c < 58) code = (code * 16) + (c - 48);
    else if (c > 64 && c < 71) code = (code * 16) + (c - 55);
    else if (c > 96 && c < 103) code = (code * 16) + (c - 87);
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
    if (!(days >= 2) || date1904 || !utils.isDayFmt(numFmt)) return days;
    // the last digit of `days` is not that of a smaller number
    const number = days - 1;
    const whole = Math.round(number * MS_PER_DAY) / MS_PER_DAY;
    return Math.abs(whole - number) < 1e-14 ? whole : number;
  },
  // The number that Excel has for the date, to the last digit: `=A1=TIME(7,0,0)` is false with another one.
  // So it is one division of two whole numbers. This one and excelToDate are right for a duration, and for a day
  // from 1900-03-01 on
  dateToExcel(d, date1904) {
    const ms = d.getTime();
    const epoch = date1904 ? EPOCH_1904 : EPOCH;
    const exact = ((epoch * MS_PER_DAY) + ms) / MS_PER_DAY;
    return DateSerial === undefined ? exact : DateSerial.find(d, ms, epoch, exact);
  },
  // The date without the parts of a millisecond of its number, as in ExcelJS
  excelToPlainDate(v, date1904) {
    return new Date(Math.round((v - (date1904 ? EPOCH_1904 : EPOCH)) * MS_PER_DAY));
  },
  // 1970-01-01 as the number of a cell
  epochOf(date1904) {
    return date1904 ? EPOCH_1904 : EPOCH;
  },
  excelToDate(v, date1904) {
    const epoch = date1904 ? EPOCH_1904 : EPOCH;
    const time = (v - epoch) * MS_PER_DAY;
    const ms = Math.round(time);
    const date = new Date(ms);
    // Almost all dates. From 1927 on this is less than the last of 15 digits. See isOther
    const isUsual = v >= 1e4 && v < 1e7;
    const gap = Math.abs(time - ms);
    if (isUsual && gap < 1e-3) return date;

    return withSerial(date, v, epoch, ms, isUsual, gap);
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
  // In a <t>, a <v> and an <f>, _x000D_ is the character with that number. A text that looks like that needs another
  // escape for its first character. See also xlsx/control-characters.js
  escapeCodes(text) {
    return text.includes('_x') ? text.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_') : text;
  },
  hasCode(text) {
    return text.includes('_x') && /_x[0-9A-Fa-f]{4}_/.test(text);
  },
  decodeCodes(text) {
    let at = text.indexOf('_x');
    if (at < 0) return text;
    // not +=, because Bun joins the pieces of such a text only when it is written
    const parts = [];
    let last = 0;
    while (at >= 0) {
      const code = codeAt(text, at + 2);
      if (code < 0) {
        at = text.indexOf('_x', at + 1);
      } else {
        parts.push(text.slice(last, at), String.fromCharCode(code));
        last = at + 7;
        at = text.indexOf('_x', last);
      }
    }
    if (!last) return text;
    parts.push(text.slice(last));
    return parts.join('');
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

  // The value of a cell with t="b". Excel writes 1 and 0, other programs true and false, and for ExcelJS both of these
  // are true. So is any other text
  parseCellBoolean(text) {
    const number = parseInt(text, 10);
    return Number.isNaN(number) ? !/^\s*false\s*$/i.test(text) : number !== 0;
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

  // Without xml:space, Excel takes away the spaces around the text of a <v> or an <f>
  isSpaced(text) {
    return typeof text === 'string' && (text.charCodeAt(0) <= 32 || text.charCodeAt(text.length - 1) <= 32);
  },

  // for what a file says and ExcelJS does not know: the models that the user sees stay as they were
  hide(object, name, value) {
    Object.defineProperty(object, name, {value, configurable: true, writable: true});
  },

  // The id of a rel in an element: `r:id`, or `r:embed` for a picture. A file may use any prefix
  relId(attributes, name = 'id') {
    const usual = attributes[`r:${name}`];
    if (usual !== undefined) return usual;
    const other = Object.keys(attributes).find(key => key.endsWith(`:${name}`) && !key.startsWith('xmlns:'));
    return other && attributes[other];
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
