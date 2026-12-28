// `row.splice` moves the cells of one row, as "shift cells" of Excel does, with what belongs to them
const JSZip = require('jszip');
const {loadAll, write, sheetText, byType, load} = require('./kept');
const {THREAD} = require('./everything');
const {patch, fileOf, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');
const {parse} = verquire('utils/references');
const {shiftFormula} = verquire('utils/splice-references');
const {moveReference, addMove} = verquire('xlsx/keep/moves');

const xmlOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  return zip.files[SHEET].async('string');
};

// [[sqref, formula]] in the file
const rulesOf = async workbook =>
  [...(await xmlOf(workbook)).matchAll(/<dataValidation [^>]*sqref="([^"]*)"[^>]*><formula1>([^<]*)</g)]
    .map(([, ref, formula]) => [ref, formula.replace(/&gt;/g, '>')])
    .sort(([a], [b]) => (a < b ? -1 : 1));

const make = (rows, columns) => {
  const workbook = new ExcelJS.Workbook();
  workbook.moveFormulas = true;
  const sheet = workbook.addWorksheet('S');
  for (let row = 1; row <= rows; row++) sheet.addRow(Array.from({length: columns}, (_k, i) => `${row}/${i + 1}`));
  return {workbook, sheet};
};
const custom = formula => ({type: 'custom', formulae: [formula]});

describe('row.splice', () => {
  it('moves the validations of its cells, and their formulas', async () => {
    const {workbook, sheet} = make(10, 6);
    sheet.dataValidations.add('D1:D10', custom('D1>1'));
    sheet.getCell('A3').dataValidation = custom('AND(E3>1,$E$3>1,E4>1,SUM(C3:E3)>1,SUM(E1:E9)>1)');
    sheet.getCell('F5').dataValidation = custom('$F5>D6');
    sheet.getRow(3).splice(2, 0, 'new');
    sheet.getRow(5).splice(1, 2);
    // as LibreOffice does
    expect(await rulesOf(workbook)).to.deep.equal([
      ['A3', 'AND(F3>1,$F$3>1,E4>1,SUM(D3:F3)>1,SUM(E1:E9)>1)'],
      ['B5', 'B5>1'],
      ['D1:D2', 'D1>1'],
      ['D4', 'D4>1'],
      ['D5', '$D5>D6'],
      ['D6:D10', 'D6>1'],
      ['E3', 'E3>1'],
    ]);
    // a cell that is gone takes its rule with it
    sheet.getRow(5).splice(2, 1);
    expect(sheet.getCell('B5').dataValidation).to.equal(undefined);
    expect(sheet.getCell('C5').dataValidation.formulae).to.deep.equal(['$C5>D6']);
  });

  it('has the right validation for each cell after many changes', async () => {
    let seed = 11;
    const random = n => {
      seed = (seed * 48271) % 2147483647;
      return seed % n;
    };
    for (let round = 0; round < 40; round++) {
      const {workbook, sheet} = make(14, 24);
      const rules = [[4, 1, 14, 2], [7, 3, 9, -3], [9, 5, 5, 0], [12, 1, 6, -1]];
      const letter = column => sheet.getColumn(column).letter;
      const grid = Array.from({length: 14}, (_r, i) => Array.from({length: 24}, (_c, k) => ({row: i + 1, column: k + 1})));
      rules.forEach(([column, top, bottom, distance], i) => {
        const [ref, target] = [`${letter(column)}${top}:${letter(column)}${bottom}`, `${letter(column + distance)}${top}`];
        sheet.dataValidations.add(ref, custom(`${target}>${i}`));
      });
      const changes = [];
      for (let i = 0; i <= random(7); i++) {
        const [row, start, removed, inserted] = [1 + random(12), 1 + random(12), random(3), random(3)];
        const isRow = random(4) > 0;
        // a cell with another value is the same one
        const kept = Math.min(removed, inserted);
        if (isRow) {
          sheet.getRow(row).splice(start, removed, ...Array.from({length: inserted}, () => 'x'));
          grid[row - 1].splice(start - 1 + kept, removed - kept, ...Array.from({length: inserted - kept}, () => undefined));
        } else {
          sheet.spliceRows(row, 0, ['x']);
          grid.splice(row - 1, 0, []);
        }
        changes.push(isRow ? [row, start, removed, inserted] : row);
      }
      const found = new Map();
      (await rulesOf(workbook)).forEach(([ref, formula]) =>
        parse(ref).refs.forEach(({row, col, endRow = row, endCol = col}) => {
          for (let r = row; r <= endRow; r++) {
            for (let c = col; c <= endCol; c++) {
              const key = `${letter(c)}${r}`;
              expect(found.has(key), key).to.equal(false);
              found.set(key, shiftFormula(parse(formula), r - row, c - col).text);
            }
          }
        })
      );
      let count = 0;
      grid.forEach((cells, r) =>
        cells.forEach((cell, c) => {
          if (!cell) return;
          const i = rules.findIndex(([column, top, bottom]) => cell.column === column && cell.row >= top && cell.row <= bottom);
          const at = `${letter(c + 1)}${r + 1}`;
          const text = `${JSON.stringify(changes)} ${at}`;
          if (i < 0) {
            expect(found.has(at), text).to.equal(false);
            return;
          }
          const target = cells.findIndex(other => other && other.column === cell.column + rules[i][3]);
          expect(found.get(at), text).to.equal(`${target < 0 ? '#REF!' : `${letter(target + 1)}${r + 1}`}>${i}`);
          count++;
        })
      );
      expect(count).to.be.above(5);
    }
  });

  it('leaves the validations where they are without moveFormulas', async () => {
    const {workbook, sheet} = make(5, 6);
    workbook.moveFormulas = false;
    sheet.dataValidations.add('D1:D5', custom('D1>1'));
    sheet.getCell('F2').dataValidation = custom('F2>1');
    sheet.getRow(2).splice(2, 1);
    sheet.getRow(3).splice(2, 0, 'new');
    expect(await rulesOf(workbook)).to.deep.equal([['D1:D5', 'D1>1'], ['F2', 'F2>1']]);
  });

  it('leaves the validations where they are if no cell moves', async () => {
    const {workbook, sheet} = make(3, 5);
    sheet.dataValidations.add('B1:D3', custom('B1>1'));
    // other values, and a row that gets empty and full again
    sheet.getRow(1).splice(2, 2, 'x', 'y');
    sheet.getRow(2).splice(1, 5);
    sheet.getRow(2).values = [1, 2, 3, 4, 5];
    sheet.getRow(3).splice(6, 0, 'x');
    expect(await rulesOf(workbook)).to.deep.equal([['B1:D3', 'B1>1']]);
  });

  it('takes little time for a rule of many rows', async function() {
    this.timeout(10000);
    const {workbook, sheet} = make(5000, 6);
    sheet.dataValidations.add('D1:D5000', custom('D1>1'));
    for (let row = 1; row <= 5000; row++) sheet.getRow(row).splice(2, 1);
    expect(await rulesOf(workbook)).to.deep.equal([['C1:C5000', 'C1>1']]);
  });

  it('takes the links of a file that no value has', async () => {
    const links = ['B1:C1', 'E1', 'D2', 'A1:B2'].map(ref => `<hyperlink ref="${ref}" location="S!${ref}"/>`).join('');
    const file = await patch(await fileOf([['a', 'b', 'b', 'd', {formula: 'A1', result: 1}], ['a', 'b', 'c', {formula: 'A1', result: 1}]]), {
      [SHEET]: xml => xml.replace('<pageMargins', () => `<hyperlinks>${links}</hyperlinks><pageMargins`),
    });
    const workbook = await load(file);
    const sheet = workbook.getWorksheet('S');
    const list = async () =>
      [...(await xmlOf(workbook)).matchAll(/<hyperlink ref="([^"]*)" location="([^"]*)"/g)].map(([, ref, to]) => `${ref} ${to}`);
    expect(await list()).to.include('E1 S!E1');
    sheet.getRow(1).splice(1, 0, 'new');
    sheet.insertRow(1, ['first']);
    sheet.getRow(2).splice(5, 1);
    sheet.getRow(3).splice(3, 1);
    const now = await list();
    expect(now).to.include('E2 S!E1');
    expect(now).to.include('C3 S!D2');
    expect(now.filter(text => /^[A-Z]1\b/.test(text))).to.deep.equal([]);
  });

  it('takes the conversation of a note, and the numbers of a dynamic array', async () => {
    const workbook = await loadAll();
    const sheet = workbook.getWorksheet('Data');
    sheet.getRow(3).splice(1, 0, 'new');
    sheet.getRow(2).splice(12, 0, 'new', 'new');
    const file = await write(workbook);
    const threads = byType(file, /threadedcomments/).map(file.text);
    expect(threads[0].match(/ ref="\w+"/g)).to.deep.equal([' ref="B3"', ' ref="B3"']);
    const comments = byType(file, /\.comments\+xml/).map(file.text)[0];
    expect(comments).to.match(new RegExp(`<comment ref="B3"[^>]* xr:uid="${THREAD}"`));
    const text = sheetText(file, 'Data');
    expect(text).to.match(/<c r="O2"[^>]* cm="1"/);
    expect(text).to.match(/<c r="P2"[^>]* vm="1"/);
    expect(text).to.match(/<c r="N2"[^>]* ph="1"/);
  });

  it('is in the same list as the changes of the whole sheet', () => {
    const inRow = {axis: 'column', start: 2, removed: 0, inserted: 1, row: 5};
    const above = {axis: 'row', start: 1, removed: 0, inserted: 1};
    const after = (text, ...moves) => moveReference(text, moves.reduce(addMove, []));
    expect(after('C5', inRow, above)).to.equal('D6');
    expect(after('C5', above, inRow)).to.equal('C6');
    expect(after('C4', above, inRow)).to.equal('D5');
    expect(after('C5:C6', inRow)).to.equal('C5:C6');
    expect(after('B5:C5', inRow, inRow)).to.equal('D5:E5');
    expect(after('B:C', inRow)).to.equal('B:C');
    expect(after('5:5', inRow)).to.equal('5:5');
    expect(after('A5:XFD5', inRow)).to.equal('A5:XFD5');
    expect(after('B6', inRow, {...inRow, row: 6})).to.equal('C6');
    expect(after('B5', {...inRow, removed: 1, inserted: 0})).to.equal(undefined);
  });
});
