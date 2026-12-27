/* eslint-disable no-bitwise, max-classes-per-file */
// The number that a date has in its file, when it has parts of a millisecond. A Date has no place for them, and
// a private field is the only one that nobody sees (not even assert.deepStrictEqual) and that takes little time:
// Object.defineProperty and a WeakMap take many times more.
// ESLint 6 cannot read this syntax, so .eslintignore has this file

// 20 bits that tell a time from another one
const mixOf = ms => Math.imul(ms | 0, 0x9e3779b1) >>> 12;

// To ask a date without the field for it takes V8 long, and most dates have none. So this has one bit for each
// millisecond that a date with the field has. Others may have the same bit: then we ask. The dates of the same
// hours are in the same 64 bytes, for those of a file are often close, and memory far from the last one is slow
const HOURS = 2 ** 25;
const marks = new Uint8Array(1 << 20);
const hoursOf = ms => (ms / HOURS) & 0x3fff;
const markOf = (hours, mix) => (hours << 9) | (mix >>> 11);

const MS_PER_DAY = 24 * 3600 * 1000;
// a number that is no date at all gives a date that is not valid, and it is that one as long as the date stays so
const isSameEnd = (serial, epoch, ms) =>
  Number.isNaN(ms) && Number.isNaN(new Date((serial - epoch) * MS_PER_DAY).getTime());

// From 1989 to 2079 the last digit of a number is one of these, so a small whole number says how far it is from
// that of the whole millisecond. With mixOf(ms), that tells whether somebody changed the date, it is one
// number of 31 bits: V8 keeps it in the field itself, and makes an object for any other
const STEPS = 2 ** 37;
const STEPS_AT = 20;
const MIX = (1 << STEPS_AT) - 1;

// The constructor of a class gives the fields of the class to the object that its parent returns
class Given {
  constructor(object) {
    return object;
  }
}

class Steps extends Given {
  #steps;

  constructor(date, steps) {
    super(date);
    this.#steps = steps;
  }

  static has(date) {
    return #steps in date;
  }

  static of(date) {
    return date.#steps;
  }
}

class Serial extends Given {
  #serial;

  constructor(date, serial) {
    super(date);
    this.#serial = serial;
  }

  // NaN if it has none
  static of(date) {
    return #serial in date ? date.#serial : NaN;
  }
}

// `date` gets a number that is so many steps from that of its time: `low` has the last 32 bits of it. Only small whole
// numbers come here, for V8 would make an object for each other one
const keepSteps = (date, steps, low, hours) => {
  const mix = mixOf(low);
  const mark = markOf(hours, mix);
  marks[mark >>> 3] |= 1 << (mark & 7);
  // eslint-disable-next-line no-new
  new Steps(date, (steps << STEPS_AT) | mix);
};

// the same for any other number
const keep = (date, serial, ms) => {
  const mark = markOf(hoursOf(ms), mixOf(ms));
  marks[mark >>> 3] |= 1 << (mark & 7);
  // eslint-disable-next-line no-new
  new Serial(date, serial);
};

// The number of a date with this time, or `exact`, the number of this time, if it has none. It has none any more if
// somebody changed it
const find = (date, ms, epoch, exact) => {
  const mix = mixOf(ms);
  const mark = markOf(hoursOf(ms), mix);
  if (((marks[mark >>> 3] >>> (mark & 7)) & 1) === 0) return exact;
  if (Steps.has(date)) {
    const steps = Steps.of(date);
    return (steps & MIX) === mix ? exact + (steps >> STEPS_AT) / STEPS : exact;
  }
  const serial = Serial.of(date);
  return Math.round((serial - epoch) * MS_PER_DAY) === ms || isSameEnd(serial, epoch, ms) ? serial : exact;
};

module.exports = {
  STEPS,
  hoursOf,
  keepSteps,
  keep,
  find,
  // V8 forgets how such an object looks when the last one is gone, and all the fast code for them with it
  first: [new Steps(new Date(0), 1), new Serial(new Date(0), 0.5)],
};
