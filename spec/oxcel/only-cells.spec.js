// A sheet with nothing but cells and merges takes a short way when rows and columns come and go. All the rest must stop it
const JSZip = require('jszip');
const {PNG} = require('./package');

const ExcelJS = verquire('exceljs');

const partsOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const names = Object.keys(zip.files).filter(name => /\.xml$/.test(name) && !/docProps/.test(name));
  return Promise.all(names.sort().map(async name => [name, await zip.files[name].async('string')]));
};

const CHANGES = {
  insertRow: sheet => sheet.insertRow(3, ['new', 1]),
  'spliceRows, one less': sheet => sheet.spliceRows(2, 2, ['new']),
  spliceColumns: sheet => sheet.spliceColumns(2, 1, ['a', 'b'], ['c']),
  duplicateRow: sheet => sheet.duplicateRow(2, 2, true),
};

const run = async (dress, change, isShort) => {
  const workbook = new ExcelJS.Workbook();
  workbook.created = workbook.modified = new Date(0);
  const [sheet, other] = ['S', 'T'].map(name => workbook.addWorksheet(name));
  for (let row = 1; row <= 9; row++) sheet.addRow([row, row * 2, `text ${row}`, row, row]);
  other.addRow([1]);
  if (dress) dress(sheet, workbook, other);
  const wasShort = sheet._hasOnlyCells();
  if (isShort !== undefined) sheet._hasOnlyCells = () => isShort;
  change(sheet);
  return {wasShort, parts: await partsOf(workbook)};
};

const list = {type: 'list', formulae: ['"a,b"']};
const rule = formula => ({ref: 'A1:A9', rules: [{type: 'expression', formulae: [formula], style: {font: {bold: true}}}]});

const THINGS = {
  table: sheet =>
    sheet.addTable({name: 'Sales', ref: 'A4', headerRow: true, columns: [{name: 'a'}, {name: 'b'}], rows: [[1, 2], [3, 4]]}),
  name: (_sheet, workbook) => workbook.definedNames.add('S!$C$5', 'Total'),
  validation: sheet => sheet.dataValidations.add('C5:C8', list),
  'validation of another sheet': (_sheet, _workbook, other) =>
    other.dataValidations.add('A1:A9', {type: 'custom', formulae: ['S!$C$5>1']}),
  format: sheet => sheet.addConditionalFormatting(rule('A1>5')),
  'format of another sheet': (_sheet, _workbook, other) => other.addConditionalFormatting(rule('S!$C$5>1')),
  picture: (sheet, workbook) => sheet.addImage(workbook.addImage({buffer: PNG, extension: 'png'}), 'C5:D7'),
  filter: sheet => (sheet.autoFilter = 'A4:C9'),
  'page break': sheet => sheet.getRow(5).addPageBreak(),
  'print area': sheet => (sheet.pageSetup.printArea = 'A1:C9'),
  'rows on each page': sheet => (sheet.pageSetup.printTitlesRow = '4:5'),
  'columns on each page': sheet => (sheet.pageSetup.printTitlesColumn = 'C:D'),
  chart: sheet => sheet.addChart({type: 'line', data: 'A1:D9'}, 'G5:K12'),
  'chart of another sheet': (_sheet, _workbook, other) => other.addChart({type: 'line', data: 'S!A1:D9'}, 'B1:E9'),
  'sheet with only a chart': (_sheet, workbook) => workbook.addChartsheet('Panel', {type: 'line', data: 'S!A1:D9'}),
  'shared formula': sheet => sheet.fillFormula('E2:E8', 'A2*2', () => 1),
  formula: (sheet, workbook) => {
    workbook.moveFormulas = true;
    sheet.getCell('E1').value = {formula: 'SUM(A1:D9)', result: 1};
  },
};

describe('A sheet when rows and columns come and go', () => {
  Object.keys(CHANGES).forEach(name => {
    const change = CHANGES[name];

    it(`is the same in the short way with only cells and merges: ${name}`, async () => {
      const cells = sheet => {
        sheet.getRow(5).height = 30;
        sheet.getRow(6).hidden = true;
        sheet.getColumn(3).width = 20;
        sheet.getCell('C5').note = 'note';
        sheet.getCell('D5').font = {bold: true};
        sheet.getCell('D6').value = {text: 'go', hyperlink: '#T!A1'};
        sheet.getCell('D7').value = {formula: 'A1', result: 1};
      };
      // one before the change, some after it, and some that it cuts
      const merges = sheet => {
        cells(sheet);
        ['A1:B1', 'A2:B4', 'C2:C3', 'D8:E9', 'A7:C7'].forEach(ref => sheet.mergeCells(ref));
      };
      const all = {};
      for (const dress of [cells, merges]) {
        const {wasShort, parts} = await run(dress, change);
        expect(wasShort).to.equal(true);
        expect(parts).to.deep.equal((await run(dress, change, false)).parts);
        all[dress.name] = JSON.stringify(parts);
      }
      expect(all.merges).to.include('mergeCell').and.not.equal(all.cells);
    });
  });

  Object.keys(THINGS).forEach(name => {
    it(`does not take the short way with this: ${name}`, async () => {
      const {wasShort} = await run(THINGS[name], CHANGES.insertRow);
      expect(wasShort).to.equal(false);
      // and there is a change that would be wrong if it did
      const all = await Promise.all(
        Object.values(CHANGES).map(async change => {
          const right = await run(THINGS[name], change);
          // a shared formula without its first cell cannot be written
          const short = await run(THINGS[name], change, true).catch(() => ({}));
          return JSON.stringify(right.parts) === JSON.stringify(short.parts);
        })
      );
      expect(all).to.include(false);
    });
  });
});
