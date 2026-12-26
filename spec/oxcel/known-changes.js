// What oxcel writes in another way than ExcelJS on purpose, about pictures, notes and printing. Each
// change has tests of its own. This takes it out of both files, so that all the rest can be compared.
// ExcelJS shows another picture at times, and has a rel for each place of a picture
const drawing = xml => xml.replace(/ r:(embed|id)="[^"]*"/g, '');

const CHANGES = [
  [/^\[Content_Types\]/, xml => xml.replace(/image\/x-(emf|wmf)/g, 'image/$1')],
  [/^xl\/drawings\/drawing\d+\.xml$/, drawing],
  [/^xl\/drawings\/_rels\//, () => ''],
];

module.exports = (name, parts) =>
  CHANGES.filter(([names]) => names.test(name)).reduce((xml, [, change]) => change(xml), parts[name].toString());
