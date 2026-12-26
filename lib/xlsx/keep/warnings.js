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
  // of a file that is written
  'macros.xlsx': 'The macros are not in the file. Only an .xlsm can have them',
  'sheets.xlsx': 'A sheet of Excel 4 macros or a dialog sheet is not in the file. Only an .xlsm can have it',
  'ribbon.xlsx': 'The changes of the ribbon are not in the file, because they call macros. Only an .xlsm can have them',
  'slicers.copy': 'The slicers and timelines are only in the first of the copies of a sheet',
  'slicers.gone': 'Some slicers or timelines are not in the file, because their pivot table or table is gone',
  'comments.gone': 'Some conversations are not in the file, because their note has changed or is gone',
  'filters.gone': 'The criteria of a filter are not in the file, because its range is another one now',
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
    if (known) known.count = this.isAgain ? Math.max(known.count, count) : known.count + count;
    else this.list.push({feature, ...(worksheet !== undefined && {worksheet}), count, message});
  }
}

module.exports = {Warnings};
