/* eslint-disable no-bitwise */
// The number that a date has in its file, when it has parts of a millisecond. A Date has no place for them, and
// a private field is the only one that nobody sees (not even assert.deepStrictEqual) and that takes little time:
// Object.defineProperty and a WeakMap take many times more.
// ESLint 6 cannot read this syntax, so .eslintignore has this file

// To ask a date without the field for it takes V8 long, and most dates have none. So this has one bit for each
// millisecond that a date with the field has. Others may have the same bit: then we ask
const marks = new Uint8Array(1 << 20);
const markOf = ms => Math.imul(ms | 0, 0x9e3779b1) >>> 9;

const MS_PER_DAY = 24 * 3600 * 1000;
// a number that is no date at all gives a date that is not valid, and it is that one as long as the date stays so
const isSameEnd = (serial, epoch, ms) =>
  Number.isNaN(ms) && Number.isNaN(new Date((serial - epoch) * MS_PER_DAY).getTime());

// The constructor of a class gives the fields of the class to the object that its parent returns
class Given {
  constructor(object) {
    return object;
  }
}

class DateSerial extends Given {
  #serial;

  constructor(date, serial) {
    super(date);
    this.#serial = serial;
    const mark = markOf(date.getTime());
    marks[mark >>> 3] |= 1 << (mark & 7);
  }

  // The number of a date with this time, or `exact` if it has none. It has none any more if somebody changed it
  static of(date, ms, epoch, exact) {
    const mark = markOf(ms);
    if (((marks[mark >>> 3] >>> (mark & 7)) & 1) === 0 || !(#serial in date)) return exact;
    const serial = date.#serial;
    return Math.round((serial - epoch) * MS_PER_DAY) === ms || isSameEnd(serial, epoch, ms) ? serial : exact;
  }
}

// V8 forgets how such an object looks when the last one is gone, and all the fast code for them with it
DateSerial.first = new DateSerial(new Date(0), 0);

module.exports = DateSerial;
