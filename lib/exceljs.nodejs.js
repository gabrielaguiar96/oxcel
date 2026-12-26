const ExcelJS = {
  Workbook: require('./doc/workbook'),
  ModelContainer: require('./doc/modelcontainer'),
  engine: require('./engine').info,
  stream: {
    xlsx: {
      WorkbookWriter: require('./stream/xlsx/workbook-writer'),
      WorkbookReader: require('./stream/xlsx/workbook-reader'),
    },
  },
};

Object.assign(ExcelJS, require('./doc/enums'));

// Not before somebody asks for them: most servers never start another process
['readRows', 'listSheets', 'IsolatedReadError'].forEach(name =>
  Object.defineProperty(ExcelJS, name, {enumerable: true, get: () => require('./isolated')[name]})
);

module.exports = ExcelJS;
