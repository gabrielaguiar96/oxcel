/* eslint-disable max-classes-per-file */
// A number in a private field of any object. It is the only place that nobody sees (not even
// assert.deepStrictEqual) and that takes little time. ESLint 6 cannot read this syntax, so .eslintignore has this file.
// Only date-serial.js loads it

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

module.exports = {Steps, Serial};
