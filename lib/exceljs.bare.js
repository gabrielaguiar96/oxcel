// this bundle is built without polyfill leaving apps the freedom to add their own
const ExcelJS = {
  Workbook: require('./doc/workbook'),
};

// Object.assign mono-fill
const Enums = require('./doc/enums');

Object.keys(Enums).forEach(key => {
  ExcelJS[key] = Enums[key];
});

// `import ExcelJS from` asks for this when TypeScript compiles it without `esModuleInterop`
Object.defineProperty(ExcelJS, 'default', {value: ExcelJS});

module.exports = ExcelJS;
