// What of a file is not in the workbook, or not in the file that is written. The list has the form of
// `workbook.warnings`: [{feature, worksheet, count, message}]. See also lib/xls/workbook.js
const MESSAGES = {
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

class Warnings {
  constructor(list = []) {
    this.list = list;
  }

  add(key, worksheet, count = 1) {
    const [feature] = key.split('.');
    const message = MESSAGES[key];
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

module.exports = {Warnings};
