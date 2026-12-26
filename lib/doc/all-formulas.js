// The formulas of a workbook, wherever they are: cells, tables, names, formats and validations
const Cell = require('./cell');
const {changeFormulas} = require('./move-formulas');
const {changeTableFormulas} = require('./splice-tables');

// `names` are the SheetNames: `names.look(formula)` gives {text, isLost}. With `isLook` nothing changes
const changeAllFormulas = (workbook, names, isLook) => {
  const change = text => names.formula(text);
  changeFormulas(workbook, text => names.look(text), Cell);
  changeTableFormulas(workbook, change, isLook);
  workbook.definedNames.changeFormulas(change);
  workbook.worksheets.forEach(worksheet => {
    const {conditionalFormattings, dataValidations} = worksheet;
    const rules = names.rules(conditionalFormattings);
    if (rules !== conditionalFormattings) worksheet.conditionalFormattings = rules;
    const {model} = dataValidations || {};
    const next = names.validations(model);
    if (next !== model) dataValidations.model = next;
  });
};

module.exports = {changeAllFormulas};
