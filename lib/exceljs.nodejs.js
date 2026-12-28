const lazy = require('./utils/lazy');

// Who chooses an engine knows at once if it does not work. Otherwise it loads with the first file
if (process.env.OXCEL_ENGINE || process.env.OXCEL_BINARY) require('./engine');

const ExcelJS = {
  Workbook: require('./doc/workbook'),
  ModelContainer: require('./doc/modelcontainer'),
  // most programs do not stream
  stream: {
    xlsx: lazy(
      {
        WorkbookWriter: () => require('./stream/xlsx/workbook-writer'),
        WorkbookReader: () => require('./stream/xlsx/workbook-reader'),
      },
      true
    ),
  },
};

Object.assign(ExcelJS, require('./doc/enums'));

// Not before somebody asks for them: most servers never start another process
['readRows', 'listSheets', 'IsolatedReadError'].forEach(name =>
  Object.defineProperty(ExcelJS, name, {enumerable: true, get: () => require('./isolated')[name]})
);

// `import ExcelJS from` asks for this when TypeScript compiles it without `esModuleInterop`
Object.defineProperty(ExcelJS, 'default', {value: ExcelJS});

module.exports = ExcelJS;
