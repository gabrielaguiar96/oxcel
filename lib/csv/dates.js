// The dates of a CSV, in the formats of Day.js. What it takes for a date and what it does not (it leaves out
// letters without brackets, and looks for numbers after the wrong ones) decides which cells are dates, so the
// steps of `read` are those of its plugin customParseFormat, and the tokens are the same.
// Day.js 1.11: MIT License, Copyright (c) 2018-present, iamkun

const MONTHS = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const SHORT_MONTHS = MONTHS.map(name => name.slice(0, 3));

const INVALID = 'Invalid Date';
const isValid = date => !Number.isNaN(date.getTime());

const pad = (value, length) => String(value).padStart(length, '0');

// ---------------------------------------------------------------------------------------------
// From a date to a text

// only some of its fields are in a format, and a date takes long to find them
const LOCAL = {
  year: date => date.getFullYear(),
  month: date => date.getMonth(),
  day: date => date.getDate(),
  weekday: date => date.getDay(),
  hours: date => date.getHours(),
  minutes: date => date.getMinutes(),
  seconds: date => date.getSeconds(),
  milliseconds: date => date.getMilliseconds(),
  // the zones of old times have seconds, or a few minutes
  offset: date => -Math.round(date.getTimezoneOffset() / 15) * 15,
};
const UTC = {
  year: date => date.getUTCFullYear(),
  month: date => date.getUTCMonth(),
  day: date => date.getUTCDate(),
  weekday: date => date.getUTCDay(),
  hours: date => date.getUTCHours(),
  minutes: date => date.getUTCMinutes(),
  seconds: date => date.getUTCSeconds(),
  milliseconds: date => date.getUTCMilliseconds(),
  offset: () => 0,
};

const zoneOf = (offset, sign) => {
  const minutes = Math.abs(offset);
  return `${offset >= 0 ? '+' : '-'}${pad(Math.floor(minutes / 60), 2)}${sign}${pad(minutes % 60, 2)}`;
};

const WRITE_TOKENS = /\[([^\]]+)]|YYYY|YY|M{1,4}|D{1,2}|d{1,4}|H{1,2}|h{1,2}|a|A|m{1,2}|s{1,2}|Z{1,2}|SSS/g;
const WRITERS = {
  YY: (date, get) => String(get.year(date)).slice(-2),
  YYYY: (date, get) => pad(get.year(date), 4),
  M: (date, get) => get.month(date) + 1,
  MM: (date, get) => pad(get.month(date) + 1, 2),
  MMM: (date, get) => SHORT_MONTHS[get.month(date)],
  MMMM: (date, get) => MONTHS[get.month(date)],
  D: (date, get) => get.day(date),
  DD: (date, get) => pad(get.day(date), 2),
  d: (date, get) => get.weekday(date),
  dd: (date, get) => DAYS[get.weekday(date)].slice(0, 2),
  ddd: (date, get) => DAYS[get.weekday(date)].slice(0, 3),
  dddd: (date, get) => DAYS[get.weekday(date)],
  H: (date, get) => get.hours(date),
  HH: (date, get) => pad(get.hours(date), 2),
  h: (date, get) => get.hours(date) % 12 || 12,
  hh: (date, get) => pad(get.hours(date) % 12 || 12, 2),
  a: (date, get) => (get.hours(date) < 12 ? 'am' : 'pm'),
  A: (date, get) => (get.hours(date) < 12 ? 'AM' : 'PM'),
  m: (date, get) => get.minutes(date),
  mm: (date, get) => pad(get.minutes(date), 2),
  s: (date, get) => get.seconds(date),
  ss: (date, get) => pad(get.seconds(date), 2),
  SSS: (date, get) => pad(get.milliseconds(date), 3),
  Z: (date, get) => zoneOf(get.offset(date), ':'),
  ZZ: (date, get) => zoneOf(get.offset(date), ''),
};

// Gives a function that writes a date in this format
const dateWriter = (format, isUtc) => {
  const parts = [];
  let end = 0;
  format.replace(WRITE_TOKENS, (token, literal, at) => {
    if (at > end) parts.push(format.slice(end, at));
    parts.push(literal || WRITERS[token]);
    end = at + token.length;
  });
  if (end < format.length) parts.push(format.slice(end));

  const get = isUtc ? UTC : LOCAL;
  return date => {
    if (!isValid(date)) return INVALID;
    let text = '';
    for (let i = 0; i < parts.length; i++) {
      const part = parts[i];
      text += typeof part === 'string' ? part : part(date, get);
    }
    return text;
  };
};

// ---------------------------------------------------------------------------------------------
// From a text to a date

const READ_TOKENS = /(\[[^[]*\])|([-_:/.,()\s]+)|(A|a|Q|YYYY|YY?|ww?|MM?M?M?|Do|DD?|hh?|HH?|mm?|ss?|S{1,3}|z|ZZ?)/g;
// Day.js has these only with another plugin, and without it there is an error for them
const LOCAL_FORMATS = /(\[[^\]]+])|(LTS?|l{1,4}|L{1,4})/g;

const ONE = /\d/;
const TWO = /\d\d/;
const ONE_OR_TWO = /\d\d?/;
const WORD = /\d*[^-_:/,()\s\d]+/;

const to = field => (time, text) => {
  time[field] = +text;
};

const wrong = () => {
  throw new RangeError(INVALID);
};

const monthOf = names => (time, text) => {
  time.month = names.indexOf(text) + 1 || wrong();
};

const halfOf = afternoon => (time, text) => {
  time.isAfternoon = text === afternoon;
};

const ordinal = day => {
  const rest = day % 100;
  const ends = ['th', 'st', 'nd', 'rd'];
  return `${day}${ends[(rest - 20) % 10] || ends[rest] || ends[0]}`;
};

const ZONE = [
  /[+-]\d\d:?(\d\d)?|Z/,
  (time, text) => {
    const [sign, hours, minutes] = text === 'Z' ? ['+', 0, 0] : text.match(/[+-]|\d\d/g);
    time.offset = (sign === '+' ? 1 : -1) * ((hours * 60) + (+minutes || 0));
  },
];

const READERS = {
  A: [WORD, halfOf('PM')],
  a: [WORD, halfOf('pm')],
  Q: [
    ONE,
    (time, text) => {
      time.month = ((text - 1) * 3) + 1;
    },
  ],
  S: [
    ONE,
    (time, text) => {
      time.milliseconds = text * 100;
    },
  ],
  SS: [
    TWO,
    (time, text) => {
      time.milliseconds = text * 10;
    },
  ],
  SSS: [/\d{3}/, to('milliseconds')],
  s: [ONE_OR_TWO, to('seconds')],
  ss: [ONE_OR_TWO, to('seconds')],
  m: [ONE_OR_TWO, to('minutes')],
  mm: [ONE_OR_TWO, to('minutes')],
  H: [ONE_OR_TWO, to('hours')],
  HH: [ONE_OR_TWO, to('hours')],
  h: [ONE_OR_TWO, to('hours')],
  hh: [ONE_OR_TWO, to('hours')],
  D: [ONE_OR_TWO, to('day')],
  DD: [TWO, to('day')],
  Do: [
    WORD,
    (time, text) => {
      const [day] = /\d+/.exec(text) || wrong();
      time.day = day;
      for (let i = 1; i <= 31; i++) if (ordinal(i) === text) time.day = i;
    },
  ],
  w: [ONE_OR_TWO, to('week')],
  ww: [TWO, to('week')],
  M: [ONE_OR_TWO, to('month')],
  MM: [TWO, to('month')],
  MMM: [WORD, monthOf(SHORT_MONTHS)],
  MMMM: [WORD, monthOf(MONTHS)],
  Y: [/[+-]?\d+/, to('year')],
  YY: [
    TWO,
    (time, text) => {
      time.year = +text + (text > 68 ? 1900 : 2000);
    },
  ],
  YYYY: [/\d{4}/, to('year')],
  Z: ZONE,
  ZZ: ZONE,
};

const dateOf = ({year, month, day, hours, minutes = 0, seconds = 0, milliseconds = 0, isAfternoon, offset, week}) => {
  // without an hour, PM says nothing
  if (isAfternoon === true && hours < 12) hours += 12;
  if (hours === undefined || (isAfternoon === false && hours === 12)) hours = 0;
  // what the format does not have is of today
  const now = year ? undefined : new Date();
  const y = year || now.getFullYear();
  let m = 0;
  if (month > 0) m = month - 1;
  // a quarter 0 is a month before the first one
  else if (!year || month) m = new Date().getMonth();
  const d = day || (year || month ? 1 : now.getDate());
  if (offset !== undefined) return new Date(Date.UTC(y, m, d, hours, minutes - offset, seconds, milliseconds));
  // one more plugin
  if (week) wrong();
  return new Date(y, m, d, hours, minutes, seconds, milliseconds);
};

// no token gives a longer text
const LONGEST = 10;

// Gives a function with the date of a text in exactly this format, or undefined
const formatReader = format => {
  const tokens = format.match(READ_TOKENS);
  let isKnown = !!tokens;
  format.replace(LOCAL_FORMATS, (_, literal) => {
    if (!literal) isKnown = false;
  });
  if (!isKnown) return () => undefined;

  const steps = tokens.map(token => READERS[token] || token.replace(/^\[|\]$/g, '').length);
  const write = dateWriter(format);
  const longest = format.length * LONGEST;
  return text => {
    // it could take long to say that it is none
    if (text.length > longest) return undefined;
    const time = {};
    let rest = text;
    let start = 0;
    for (let i = 0; i < steps.length; i++) {
      const step = steps[i];
      if (typeof step === 'number') {
        start += step;
      } else {
        const found = step[0].exec(rest.slice(start));
        if (!found) return undefined;
        try {
          step[1](time, found[0]);
        } catch (error) {
          return undefined;
        }
        // the first one that looks like this, as Day.js
        rest = rest.replace(found[0], '');
      }
    }
    let date;
    try {
      date = dateOf(time);
    } catch (error) {
      return undefined;
    }
    return isValid(date) && write(date) === text ? date : undefined;
  };
};

// What Day.js does without a format
const ANY = /^(\d{4})[-/]?(\d{1,2})?[-/]?(\d{0,2})[Tt\s]*(\d{1,2})?:?(\d{1,2})?:?(\d{1,2})?[.:]?(\d+)?$/;
const readAny = text => {
  const found = /Z$/i.test(text) ? null : ANY.exec(text);
  let date;
  if (found) {
    const [, year, month, day, hours, minutes, seconds, fraction = '0'] = found;
    date = new Date(year, month - 1 || 0, day || 1, hours || 0, minutes || 0, seconds || 0, fraction.slice(0, 3));
  } else date = new Date(text);
  return isValid(date) ? date : undefined;
};

const firstOf = readers => text => {
  for (let i = 0; i < readers.length; i++) {
    const date = readers[i](text);
    if (date) return date;
  }
  return undefined;
};

const dateReader = format => {
  if (typeof format === 'string') return formatReader(format);
  return Array.isArray(format) ? firstOf(format.map(dateReader)) : readAny;
};

// ---------------------------------------------------------------------------------------------
// Most texts are no date

const DIGITS = ['YYYY', 'YY', 'M', 'MM', 'D', 'DD', 'H', 'HH', 'h', 'hh', 'm', 'mm', 's', 'ss', 'SSS'];

// A quick test for a format: a text that fails it cannot be a date. If the format has something else than
// digits and signs (names of months, for example), all the texts pass
const mayBeDate = format => {
  let isKnown = typeof format === 'string';
  const source = String(format).replace(/\[([^\]]+)]|([a-z])\2*|[^]/gi, (part, literal) => {
    if (DIGITS.includes(part)) return '-?\\d{1,4}';
    if (part === 'Z' || part === 'ZZ') return '[-+]\\d{1,4}:?\\d{0,2}';
    if (literal === undefined && /[a-z]/i.test(part)) isKnown = false;
    return (literal === undefined ? part : literal).replace(/[\\^$.*+?()[\]{}|/-]/g, '\\$&');
  });
  const regex = isKnown && new RegExp(`^${source}$`);
  return text => !regex || regex.test(text);
};

// The first of the formats that has the date of a text, or undefined
const datesReader = formats =>
  firstOf(
    formats.map(format => {
      const mayBe = mayBeDate(format);
      const read = dateReader(format);
      return text => (mayBe(text) ? read(text) : undefined);
    })
  );

module.exports = {dateWriter, datesReader};
