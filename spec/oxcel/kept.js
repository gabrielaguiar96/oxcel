// What the specs of the things that are kept from a file have in common
const {check} = require('./package');
const {everything, pack} = require('./everything');

const ExcelJS = verquire('exceljs');

const load = async (buffer, options) => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer, options);
  return wb;
};
const MACROS = {macros: true};
const write = async (wb, options = MACROS) => check(await wb.xlsx.writeBuffer(options));

// the file with everything, with other parts
const all = change => {
  const parts = everything();
  if (change) change(parts);
  return pack(parts);
};
const loadAll = async change => load(await all(change));
const replace = (parts, name, from, to) => {
  const part = parts[name];
  const text = Array.isArray(part) ? part[0] : part;
  if (!text.includes(from)) throw new Error(`${name} has no ${from}`);
  if (Array.isArray(part)) part[0] = text.replace(from, () => to);
  else parts[name] = text.replace(from, () => to);
};

const features = wb => wb.warnings.map(({feature}) => feature).sort();
const sheetText = (file, sheet) => file.text(file.sheets.find(({name}) => name === sheet).part);
const byType = (file, pattern) => file.names.filter(name => pattern.test(file.typeOf(name) || ''));
const only = (file, pattern) => {
  const names = byType(file, pattern);
  expect(names, String(pattern)).to.have.length(1);
  return file.text(names[0]);
};

module.exports = {load, write, all, loadAll, replace, features, sheetText, byType, only, MACROS};
