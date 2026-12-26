// The workbook of data/formats.xls, with what LibreOffice keeps in an .xls. To make that file again:
//   node spec/oxcel/xls-formats.js formats.xlsx
//   soffice --headless --convert-to xls formats.xlsx
const FORMATS = ['0.00', '#,##0.00', '0%', '0.00%', 'dd/mm/yyyy', 'dd/mm/yyyy hh:mm:ss', '[h]:mm', '0.00" EUR"', '#,##0" kg"', '@', '0.00E+00', '000-0000', '[>100]0.0;0.00'];
const BORDERS = ['thin', 'medium', 'thick', 'dotted', 'dashed', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];
const COLORS = ['FFFFCC00', 'FF0066CC', 'FF123456', 'FFFFFFFF', 'FF000000'];
const FONTS = [
  {name: 'Arial', size: 8},
  {name: 'Calibri', size: 11, bold: true},
  {name: 'Times New Roman', size: 20, italic: true},
  {name: 'Arial', size: 10.5, underline: true},
  {name: 'Arial', size: 10, underline: 'double'},
  {name: 'Arial', size: 10, strike: true},
  {name: 'Arial', size: 10, color: {argb: 'FFFF6600'}},
  {name: 'Arial', size: 10, vertAlign: 'superscript'},
  {name: 'Arial', size: 10, vertAlign: 'subscript'},
  {name: 'Courier New', size: 14, bold: true, italic: true, color: {argb: 'FF008000'}},
  {name: 'Arial', size: 10, color: {argb: 'FF123456'}},
];
const ALIGNMENTS = [
  {horizontal: 'left'},
  {horizontal: 'center'},
  {horizontal: 'right'},
  {horizontal: 'fill'},
  {horizontal: 'justify', wrapText: true},
  {vertical: 'top'},
  {vertical: 'middle'},
  {wrapText: true},
  {shrinkToFit: true},
  {horizontal: 'left', indent: 3},
  {readingOrder: 'rtl'},
];
const FORMULAS = [
  'SUM(A1:A3)',
  'A1+$A$2*A$3-$A1',
  'IF(A1>5,"say ""x""","no")',
  'Formats!A1&"é"',
  "SUM('Hidden one'!A1:B2)",
  'IFERROR(A1/0,-1)',
  'SUMIFS(A1:A3,A1:A3,">5")',
  'VLOOKUP(10,A1:B3,1,FALSE)',
  'SUM({1,2;3,4})',
  'SUM(A:A)',
  '-A1^2%',
  '(A1+A2)*A3',
  'CONCATENATE("a",,"b")',
  'Tax*2',
  'A1<>A2',
  'NETWORKDAYS(A1,A2)',
  'SUBTOTAL(9,A1:A3)',
];

const make = ExcelJS => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Formats', {properties: {tabColor: {argb: 'FFFF0000'}}});
  FORMATS.forEach((numFmt, i) => {
    sheet.getCell(i + 1, 1).value = 1234.5 + i;
    sheet.getCell(i + 1, 1).numFmt = numFmt;
  });
  BORDERS.forEach((style, i) => {
    const cell = sheet.getCell(i + 1, 2);
    cell.value = style;
    cell.border = {
      left: {style, color: {argb: 'FF00FF00'}},
      right: {style, color: {argb: 'FFFF0000'}},
      top: {style, color: {argb: 'FF0000FF'}},
      bottom: {style, color: {argb: 'FFFF9900'}},
    };
  });
  sheet.getCell('B15').border = {diagonal: {up: true, down: false, style: 'thin', color: {argb: 'FFFF00FF'}}};
  sheet.getCell('B16').border = {diagonal: {up: true, down: true, style: 'thick', color: {argb: 'FFFF00FF'}}};
  COLORS.forEach((argb, i) => {
    sheet.getCell(i + 1, 3).fill = {type: 'pattern', pattern: 'solid', fgColor: {argb}};
  });
  FONTS.forEach((font, i) => {
    sheet.getCell(i + 1, 4).value = `font ${i}`;
    sheet.getCell(i + 1, 4).font = font;
  });
  ALIGNMENTS.forEach((alignment, i) => {
    sheet.getCell(i + 1, 5).value = `alignment ${i}`;
    sheet.getCell(i + 1, 5).alignment = alignment;
  });
  sheet.getCell('F1').value = {
    richText: [
      {text: 'plain '},
      {font: {bold: true, size: 12, name: 'Arial', color: {argb: 'FFFF0000'}}, text: 'bold'},
      {font: {italic: true, size: 10, name: 'Arial'}, text: ' itálico \u{1F600}'},
    ],
  };
  sheet.getCell('F2').value = {text: 'web', hyperlink: 'https://example.com/a?b=1&c=2'};
  sheet.getCell('F4').value = new Date(Date.UTC(2024, 1, 29, 13, 30));
  sheet.getCell('F4').numFmt = 'dd/mm/yyyy hh:mm';
  sheet.getCell('F5').value = 1;
  sheet.getCell('F5').protection = {locked: false, hidden: true};
  [6.5, 25, 12.5, 40, 18, 30].forEach((width, i) => {
    sheet.getColumn(i + 1).width = width;
  });
  sheet.getColumn(8).hidden = true;
  sheet.getColumn(9).width = 3;
  sheet.getColumn(10).outlineLevel = 1;
  sheet.getRow(3).height = 33;
  sheet.getRow(5).hidden = true;
  sheet.getRow(7).outlineLevel = 1;
  sheet.getRow(30).height = 51;
  sheet.getCell('G10').value = 'merged';
  sheet.mergeCells('G10:J12');
  sheet.mergeCells('G14:G16');
  Object.assign(sheet.pageSetup, {
    orientation: 'landscape',
    paperSize: 9,
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: {left: 0.5, right: 0.6, top: 0.7, bottom: 0.8, header: 0.3, footer: 0.4},
    horizontalCentered: true,
    printTitlesRow: '1:2',
    printArea: 'A1:F20',
  });

  workbook.addWorksheet('Hidden one', {state: 'hidden'});
  const formulas = workbook.addWorksheet("Joe's");
  [10, 20, 5.5].forEach((value, i) => {
    formulas.getCell(i + 1, 1).value = value;
  });
  FORMULAS.forEach((formula, i) => {
    formulas.getCell(i + 1, 2).value = {formula, result: 0};
  });
  workbook.definedNames.add("'Joe''s'!$A$1", 'Tax');
  workbook.definedNames.add('Formats!$A$1:$C$5', 'Area');
  return workbook;
};

module.exports = make;

if (require.main === module) {
  make(require('../../lib/exceljs.nodejs')).xlsx.writeFile(process.argv[2]);
}
