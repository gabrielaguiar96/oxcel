// The elements of a sheet have a fixed order in the format, and Excel sees damage in a file that breaks
// it. ExcelJS does so for a table with a note in the same sheet (its issues 1369, 1429 and 1616),
// and for some sheets of the streaming writer.
const JSZip = require('jszip');
const {PassThrough} = require('stream');
const {ORDER} = require('./oracle');

const ExcelJS = verquire('exceljs');

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const fill = async (workbook, sheet) => {
  const image = workbook.addImage({base64: PNG, extension: 'png'});
  sheet.columns = [{width: 20}, {width: 10}];
  sheet.getCell('A1').value = 1;
  sheet.getCell('A2').value = {text: 'link', hyperlink: 'https://example.com'};
  sheet.getCell('A3').value = 3;
  sheet.getCell('A3').note = 'a note';
  sheet.getCell('A4').dataValidation = {type: 'list', formulae: ['"a,b"']};
  sheet.mergeCells('B1:B2');
  sheet.autoFilter = 'A1:B1';
  sheet.pageSetup.horizontalCentered = true;
  sheet.headerFooter.oddHeader = 'header';
  sheet.addBackgroundImage(image);
  sheet.addConditionalFormatting({
    ref: 'A1:A9',
    rules: [{type: 'cellIs', operator: 'greaterThan', formulae: [1], style: {font: {bold: true}}}],
  });
  await sheet.protect('secret', {spinCount: 1});
  sheet.getRow(5).getCell(1).value = 5;
  sheet.getRow(5).addPageBreak();
  return image;
};

const elementsOf = async buffer => {
  const zip = await JSZip.loadAsync(buffer);
  const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const found = ORDER.map(name => [name, xml.search(new RegExp(`<${name}[ />]`))]).filter(([, at]) => at >= 0);
  return found.sort(([, a], [, b]) => a - b).map(([name]) => name);
};

const inOrder = names => ORDER.filter(name => names.includes(name));

describe('order of the elements of a sheet', () => {
  it('of a workbook', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('a');
    const image = await fill(workbook, sheet);
    sheet.addImage(image, 'F1:G3');
    sheet.addTable({name: 'T', ref: 'D1', headerRow: true, columns: [{name: 'x'}], rows: [[1], [2]]});
    const names = await elementsOf(await workbook.xlsx.writeBuffer());
    expect(names).to.include.members(['drawing', 'legacyDrawing', 'picture', 'tableParts']);
    expect(names).to.deep.equal(inOrder(names));
  });

  it('of the streaming writer', async () => {
    const stream = new PassThrough();
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk));
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useStyles: true});
    await fill(workbook, workbook.addWorksheet('a'));
    await workbook.commit();
    const names = await elementsOf(Buffer.concat(chunks));
    expect(names).to.include.members(['sheetProtection', 'hyperlinks', 'legacyDrawing', 'picture', 'rowBreaks']);
    expect(names).to.deep.equal(inOrder(names));
  });
});
