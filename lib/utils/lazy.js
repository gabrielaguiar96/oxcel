// An object whose values are made the first time that somebody asks for them. Most of its uses are for
// modules that only some workbooks need, like those for charts, notes or .xls: each file takes time
// when a process starts.
//   const lazy = require('../utils/lazy')({ZipBuilder: () => require('./zip-builder')});
//   new lazy.ZipBuilder()
// `Object.keys` gives only those that are made, or all of them with `isPublic`.
// The getters come all at once: one by one, the object changes with each of them, and with 20 of them in worksheet.js Bun
// took 4% longer to read small files
module.exports = (makers, isPublic = false) => {
  const lazy = {};
  const all = {};
  Object.keys(makers).forEach(name => {
    const set = value => {
      Object.defineProperty(lazy, name, {value, configurable: true, enumerable: true, writable: true});
      return value;
    };
    all[name] = {configurable: true, enumerable: isPublic, get: () => set(makers[name]()), set};
  });
  return Object.defineProperties(lazy, all);
};
