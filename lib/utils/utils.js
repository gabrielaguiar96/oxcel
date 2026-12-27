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
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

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

// A date of a file that has parts of a millisecond, for as long as nobody asks for it. To make it a Date takes
// time, and who opens a file and writes it again needs only the number
class FileDate {
  constructor(serial, date1904) {
    this.serial = serial;
    this.date1904 = date1904;
  }

  toDate() {
    const date = new Date(Math.round((this.serial - (this.date1904 ? EPOCH_1904 : EPOCH)) * MS_PER_DAY));
    if (!DateSerial) DateSerial = require('./date-serial');
    // eslint-disable-next-line no-new
    new DateSerial(date, this.serial);
    return date;
  }

  toExcel(date1904) {
    return this.date1904 === !!date1904 ? this.serial : utils.dateToExcel(this.toDate(), date1904);
  }
}

// the number in `000D_`, or -1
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

// V8 forgets how such an object looks when the last one is gone, and all the fast code for them with it
FileDate.first = new FileDate(0.5, false);

// `instanceof` takes longer, and somebody asks this for each cell
const isFileDate = value => typeof value === 'object' && value !== null && value.serial !== undefined;

const utils = {
  isFileDate,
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
  // The number that Excel has for the date, to the last digit: `=A1=TIME(7,0,0)` is false with another one.
  // So it is one division of two whole numbers
  dateToExcel(d, date1904) {
    const ms = d.getTime();
    const epoch = date1904 ? EPOCH_1904 : EPOCH;
    const exact = ((epoch * MS_PER_DAY) + ms) / MS_PER_DAY;
    return DateSerial === undefined ? exact : DateSerial.of(d, ms, epoch, exact);
  },
  excelToDate(v, date1904) {
    const date = utils.excelToPlain(v, date1904);
    return isFileDate(date) ? date.toDate() : date;
  },
  // The same for a row, that has a FileDate until somebody asks for the cell
  excelToPlain(v, date1904) {
    const epoch = date1904 ? EPOCH_1904 : EPOCH;
    const time = (v - epoch) * MS_PER_DAY;
    const ms = Math.round(time);
    // Almost all dates. From 1927 on the first gap is less than the last of 15 digits, and the second one is more.
    // See isOther
    if (v >= 1e4 && v < 1e8) {
      const gap = Math.abs(time - ms);
      if (gap < 1e-3) return new Date(ms);
      if (gap > 6e-7 * v) return new FileDate(v, !!date1904);
    }
    const exact = ((epoch * MS_PER_DAY) + ms) / MS_PER_DAY;
    // a number after the last day of a Date gives a date that is not valid
    if (Math.abs(ms) > LAST_MS || (exact !== v && isOther(v, exact))) return new FileDate(v, !!date1904);
    return new Date(ms);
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
  // escape for its first character. See also xlsx/control-characters.js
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
  // The id of a rel. Its prefix is r in most files, but <sheet xmlns:ns="..." ns:id="rId1"/> is fine too
  relIdOf({attributes}) {
    if (attributes['r:id'] !== undefined) return attributes['r:id'];
    const name = Object.keys(attributes).find(
      key => key.endsWith(':id') && (attributes[`xmlns:${key.slice(0, -3)}`] || RELATIONSHIPS) === RELATIONSHIPS
    );
    return name && attributes[name];
  },
  validInt(value) {
    const i = parseInt(value, 10);
    return !Number.isNaN(i) ? i : 0;
  },

  isDateFmt(fmt) {
    if (!fmt) {
      return false;
    }

    // must remove what is only a text: after a \, _ or *, and all chars inside quotes and []
    fmt = fmt.replace(/[\\_*][^]?|"[^"]*"?|\[[^\]]*\]?/g, '');
    // then check for date formatting chars
    return /[ymdhMsb]/.test(fmt);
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
  // The value of a cell with t="b". Excel writes 1 and 0, other programs true and false. Any other text
  // is true, as in ExcelJS
  cellBoolean(text) {
    return !/^\s*false\s*$/i.test(text) && parseInt(text, 10) !== 0;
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
