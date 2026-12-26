// What oxcel writes in another way than ExcelJS on purpose, about pictures, notes and printing. Each
// change has tests of its own. This takes it out of both files, so that all the rest can be compared.
// ExcelJS shows another picture at times, and has a rel for each place of a picture. It writes no size,
// and one creationId for all
const drawing = xml =>
  xml
    .replace(/ r:(embed|id)="[^"]*"/g, '')
    .replace(/<a:off [^>]*><a:ext c[^>]*>/g, '')
    .replace(/(<a16:creationId [^>]*id=")[^"]*/g, '$1');

// `'S'!$A1:$C9` in ExcelJS, and one name for each area
const areas = xml => xml.replace(/<definedName name="_xlnm.Print_Area"[^>]*>[^<]*<\/definedName>/g, all => all.replace(/\$(?=\d)/g, ''));

const CHANGES = [
  [/^xl\/workbook\.xml$/, areas],
  [/^\[Content_Types\]/, xml => xml.replace(/image\/x-(emf|wmf)/g, 'image/$1')],
  [/^xl\/drawings\/drawing\d+\.xml$/, drawing],
  [/^xl\/drawings\/_rels\//, () => ''],
  // ExcelJS gives all notes the same size, and the same author
  [/^xl\/comments\d+\.xml$/, xml => xml.replace(/<authors>.*?<\/authors>/, '').replace(/authorId="\d+"/g, '')],
  [/^xl\/drawings\/vmlDrawing\d+\.vml$/, xml => xml.replace(/width:[\d.]+pt;height:[\d.]+pt/g, '').replace(/<x:Anchor>[^<]*/g, '')],
];

module.exports = (name, parts) =>
  CHANGES.filter(([names]) => names.test(name)).reduce((xml, [, change]) => change(xml), parts[name].toString());
