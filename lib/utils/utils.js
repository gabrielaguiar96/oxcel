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
// What `xmlEncode` takes out of a text
/* eslint-disable no-control-regex */
const needsCodes = /_x|[\0-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff]/;
const codeRegex = /_(?=x[0-9A-Fa-f]{4}_)|[\0-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff]/g;
/* eslint-enable no-control-regex */
const codeOf = c => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`;

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

// A date of a file has a number with parts of a millisecond at times, that a Date has no place for. It
// counts as long as nobody changes the date
const serials = new WeakMap();
let hasSerials = false;
const MS_PER_DAY = 24 * 3600 * 1000;
const firstDay = date1904 => (date1904 ? 25569 - 1462 : 25569);
const toMs = (serial, date1904) => Math.round((serial - firstDay(date1904)) * MS_PER_DAY);
// one division of two whole numbers, so that it is the same as in Excel
const toSerial = (ms, date1904) => {
  const start = firstDay(date1904) * MS_PER_DAY;
  return (start + ms) / MS_PER_DAY;
};

const utils = {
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
  // The number that Excel has for the date, to the last digit: `=A1=TIME(7,0,0)` is false with another one
  dateToExcel(d, date1904) {
    const ms = d.getTime();
    const serial = hasSerials ? serials.get(d) : undefined;
    if (serial !== undefined && Object.is(new Date(toMs(serial, date1904)).getTime(), ms)) return serial;
    return toSerial(ms, date1904);
  },
  excelToDate(v, date1904) {
    const ms = toMs(v, date1904);
    const date = new Date(ms);
    if (toSerial(ms, date1904) !== v && !Number.isNaN(v)) {
      serials.set(date, v);
      hasSerials = true;
    }
    return date;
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
  // In a <t>, _x0001_ is the character with that number: XML has no place for some characters. A text
  // that looks like that needs another escape for its first character
  escapeCodes(text) {
    return needsCodes.test(text) ? text.replace(codeRegex, c => (c === '_' ? '_x005F_' : codeOf(c))) : text;
  },
  decodeCodes(text) {
    if (!text.includes('_x')) return text;
    return text.replace(/_x([0-9A-Fa-f]{4})_/g, (_match, code) => String.fromCharCode(parseInt(code, 16)));
  },
  // If a part of a file has a \r that is not only the end of a line of XML
  hasReturns(xml) {
    return /_x000D_/i.test(xml);
  },
  // An XML parser gives \n for a \r and for \r\n, so in a <t> it needs a number to be the same again
  encodeReturns(xml) {
    return xml.includes('\r') ? xml.replace(/\r/g, '_x000D_') : xml;
  },
  // For the `phonetics` of the shared strings: what has to be written for `xml`, or undefined if it is good
  withReturns(phonetics) {
    return (value, xml) => {
      const own = phonetics && phonetics(value, xml);
      const now = utils.encodeReturns(own || xml);
      return own || now !== xml ? now : undefined;
    };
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
