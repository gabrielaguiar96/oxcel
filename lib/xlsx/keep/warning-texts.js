// The messages of warnings.js. Most files need none of them
module.exports = {
  strict: 'This is a "Strict Open XML" file. Only what oxcel models is read',
  parts: 'Some parts of the file are missing, damaged or have a wrong type, and are not kept',
  'parts.all': 'What oxcel does not model cannot be read, and is not kept',
  elements: 'Some elements need a part that is missing, damaged or has a wrong type, and are not kept',
  shapes: 'Some charts or shapes need a part that is missing, damaged or has a wrong type, and are not kept',
  controls: 'Some controls need a part that is missing, damaged or has a wrong type, and are not kept',
  sheets:
    'A chart sheet, dialog sheet or macro sheet needs a part that is missing, damaged or has a wrong type, and is not kept',
  macros: 'The macros are not what the file says that they are, and are not kept',
  externalLinks: 'The links to other workbooks are not whole, and are not kept',
  signatures: 'The file has a digital signature. It is not kept, because a change makes it wrong',
  sharedWorkbook: 'The history of changes of a shared workbook is not kept, because it does not have the new ones',
  overlappingHyperlinks: 'Some cells had more than one hyperlink. A cell has only one here and in the file that is written',
  'overlappingHyperlinks.many':
    'Some cells had more than one hyperlink, and there may be more of them than the count says. A cell has only one here and in the file that is written',
  // of a file that is written
  'macros.xlsx': 'The macros are not in the file. Only an .xlsm can have them',
  'macros.names':
    'Some names have a function of Excel 4 macros, like GET.CELL or EVALUATE, and are not in the file. Only an .xlsm can have them',
  'sheets.xlsx': 'A sheet of Excel 4 macros or a dialog sheet is not in the file. Only an .xlsm can have it',
  'ribbon.xlsx': 'The changes of the ribbon are not in the file, because they call macros. Only an .xlsm can have them',
  'slicers.copy': 'The slicers and timelines are only in the first of the copies of a sheet',
  'slicers.gone': 'Some slicers or timelines are not in the file, because their pivot table or table is gone',
  'comments.gone': 'Some conversations are not in the file, because their note has changed or is gone',
  'filters.gone': 'The criteria of a filter are not in the file, because its range is another one now',
  'formulas.sheets':
    'Some formulas are about a sheet that is not in the file, such as one with macros. The file has their last value. The workbook still has the formulas, and `cells` and `formulas` of this warning say the first ones',
  'formulas.names':
    'Some formulas or links say a name that another sheet had before, and are about the sheet that has it now. Set workbook.moveFormulas = true before a sheet gets another name, and the formulas follow their sheet',
  'formulas.taken':
    'Some formulas or names are from before a sheet was removed and this one got its name. They are about this one now',
  'formulas.late':
    'workbook.moveFormulas was set after some sheets had got other names, and some formulas can be about another sheet than before. Set it before a sheet gets another name',
  'formulas.written':
    'Some formulas or links were written before this sheet got another name, and can say the old one. Give the sheets their names before that',
  'formulas.rules':
    'A format or a validation about another sheet needs too many parts after so many changes of rows or columns. Its formula is wrong for some of the cells',
  cellPictures:
    'Some new pictures in cells are not in the file, because its metadata has a form that oxcel does not know',
  'elements.foreign':
    'What a sheet has in common with its old workbook is not in the file, because it came from another one',
  // of cells
  'formulas.shared':
    'Some cells have the formula of another cell, and the file does not say which one or has it later. They have only their last result',
  // of an .xlsb. `names` is counted, the others are of a sheet
  'formulas.xlsb': 'Some formulas of the .xlsb have something that oxcel does not know. Their cells have the last result',
  'names.xlsb': 'Some names of the .xlsb have a formula with something that oxcel does not know, and are not kept',
  'rules.xlsb':
    'Some conditional formats of the .xlsb have a formula with something that oxcel does not know, and are not kept',
  'validations.xlsb':
    'Some data validations of the .xlsb have a formula with something that oxcel does not know, and are not kept',
  'sparklines.xlsb': 'Some sparklines of the .xlsb have a formula with something that oxcel does not know, and are not kept',
  'filters.xlsb': 'A filter or an order of the .xlsb has criteria that oxcel does not read from this format',
  'slicers.xlsb': 'The slicers and timelines of an .xlsb are not kept',
  'pivotTables.xlsb': 'The pivot tables of an .xlsb are not kept. Their cells are there as values',
  'queryTables.xlsb': 'The queries to other data of an .xlsb are not kept. Their cells have the last result',
  'cubes.xlsb': 'The cells of an OLAP cube in an .xlsb are not connected to it any more. They have the last result',
  'smartTags.xlsb': 'The smart tags of the .xlsb are not kept',
  'webPublishing.xlsb': 'What the .xlsb says about its web pages is not kept',
  'webExtensions.xlsb': 'The connections of the .xlsb with Office Add-ins are not kept',
  'sharedWorkbook.xlsb': 'The history of changes of a shared workbook is not kept',
  // of an .ods
  'formulas.ods': 'Some formulas of the .ods have something that Excel or oxcel does not know. Their cells have the last result',
  'names.ods': 'Some names of the .ods have something that Excel or oxcel does not know, and are not kept',
  'rules.ods': 'Some conditional formats of the .ods are not in Excel, or have a formula that is not, and are not kept',
  'validations.ods': 'Some data validations of the .ods are not in Excel, or have a formula that is not, and are not kept',
  'hyperlinks.ods': 'Some cells of the .ods have more than one hyperlink. A cell has only the first one here',
  'emptyCells.ods': 'A long area of the .ods has only empty cells with a format, and they have none here',
  'columnBreaks.ods': 'The page breaks before columns of an .ods are not kept',
  'subTables.ods': 'Some cells of the .ods have a table in them, and it is not kept',
  'detective.ods': 'The arrows of the detective of an .ods are not kept',
  'controls.ods': 'The controls and forms of an .ods are not kept',
  'shapes.ods': 'The shapes and text boxes of an .ods are not kept',
  'charts.ods': 'The charts of an .ods are not kept',
  'objects.ods': 'The objects of other programs in an .ods are not kept',
  'images.ods': 'Some pictures of the .ods are not in the file, or have a type that Excel does not show, and are not kept',
  'scenarios.ods': 'The scenarios of an .ods are not kept',
  'sparklines.ods': 'The sparklines of an .ods are not kept',
  'protection.ods': 'The sheet stays protected, but without the password that it has in the .ods',
  'workbookProtection.ods': 'The protection of the structure of an .ods is not kept',
  'filters.ods': 'A filter of the .ods has criteria that oxcel does not read from this format. The rows that it hides are hidden',
  'pivotTables.ods': 'The pivot tables of an .ods are not kept. Their cells are there as values',
  'sharedWorkbook.ods': 'The changes that the .ods remembers are not kept',
  'externalLinks.ods': 'The links of the .ods to other files are not kept. Their cells have the last result',
  'macros.ods': 'The macros of an .ods are not kept',
  // of a file that `WorkbookReader` reads
  'formulas.stream':
    'Some cells have no text of their formula: it is in a cell that is not in the file or comes later, it is a data table, or the formulas are too long. Their result is there',
  'charts.stream': 'The charts of the file are not in a stream',
  'images.stream': 'The images of the file are not in a stream',
  'shapes.stream': 'The file has drawings. Their shapes and text boxes, if they have some, are not in a stream',
  'diagrams.stream': 'The diagrams of SmartArt are not in a stream',
  'pivotTables.stream': 'The pivot tables are not in a stream. Their cells are there as values',
  'tables.stream': 'The tables are not in a stream. Their cells are there',
  'queryTables.stream': 'The queries to other data and the data model are not in a stream. Their cells have the last result',
  'slicers.stream': 'The slicers and timelines are not in a stream',
  'comments.stream': 'The notes and conversations of the cells are not in a stream',
  'controls.stream': 'The controls and the documents of other programs are not in a stream',
  'sheets.stream': 'The chart sheets, dialog sheets and macro sheets are not in a stream',
  'externalLinks.stream': 'The links to other workbooks are not in a stream. Their cells have the last result',
  'macros.stream': 'The macros are not in a stream',
  'ribbon.stream': 'The changes of the ribbon are not in a stream',
  'signatures.stream': 'The file has a digital signature. A stream does not say if it is right',
  'sharedWorkbook.stream': 'The history of changes of a shared workbook is not in a stream',
};
