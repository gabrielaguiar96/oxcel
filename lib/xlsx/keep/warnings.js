// What of a file is not in the workbook, or not in the file that is written. The list has the form of
// `workbook.warnings`: [{feature, worksheet, count, message}]. See also lib/xls/workbook.js
class Warnings {
  constructor(list = []) {
    this.list = list;
  }

  add(key, worksheet, count = 1) {
    const [feature] = key.split('.');
    const message = require('./warning-texts')[key];
    const known = this.list.find(item => item.message === message && item.worksheet === worksheet);
    // a file that is written again has the same ones
    if (known) {
      known.count = this.isAgain ? Math.max(known.count, count) : known.count + count;
      return known;
    }
    const item = {feature, ...(worksheet !== undefined && {worksheet}), count, message};
    this.list.push(item);
    return item;
  }
}

// Adds those of a file that is written to those of the workbook
const addAll = (all, list) => {
  list.forEach(item => {
    const known = all.find(({message, worksheet}) => message === item.message && worksheet === item.worksheet);
    // the same workbook in another file
    if (known) known.count = item.count;
    else all.push(item);
  });
};

module.exports = {Warnings, addAll};
