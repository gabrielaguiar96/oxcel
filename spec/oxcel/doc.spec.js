// The compact rows must behave like the rows of the original ExcelJS.
const Original = require('exceljs-original');
require('./corrected');
const {operations, apply} = require('./random-sheet');

const ExcelJS = verquire('exceljs');

describe('compact rows', () => {
  it('give the same sheet as the original after random operations', function() {
    this.timeout(60000);
    for (let seed = 1; seed <= 150; seed++) {
      const list = operations(seed, 25);
      const expected = apply(Original, list, true).steps;
      const actual = apply(ExcelJS, operations(seed, 25), true).steps;
      expected.forEach((step, i) => {
        expect(actual[i], `seed ${seed}, step ${i}`).to.deep.equal(step);
      });
    }
  });

  it('keep the value of the time of the call when the user changes the object later', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    const value = {formula: 'A1', result: 1};
    ws.addRow([value]);
    value.formula = 'B1';
    ws.addRow([value]);
    expect(ws.getCell('A1').formula).to.equal('A1');
    expect(ws.getCell('A2').formula).to.equal('B1');
  });

  it('change the style of one cell only through cell.style', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    ws.columns = [{style: {numFmt: '0.00'}}];
    ws.addRow([1]);
    ws.addRow([2]);
    ws.getCell('A1').style.font = {bold: true};
    expect(ws.getCell('A1').style).to.deep.equal({numFmt: '0.00', font: {bold: true}});
    expect(ws.getCell('A2').style).to.deep.equal({numFmt: '0.00'});
    ws.addRow([3]);
    expect(ws.getCell('A3').style).to.deep.equal({numFmt: '0.00'});
    expect(ws.getColumn(1).style).to.deep.equal({numFmt: '0.00'});
  });

  it('give each cell the same style as the original after random changes of styles', function() {
    this.timeout(60000);
    const pool = () => ({
      numFmt: ['0.00', 'dd/mm/yyyy', '@', '', undefined, null],
      font: [{bold: true}, {size: 9}, {size: 9}, undefined, null],
      fill: [{type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFF0000'}}, undefined],
      border: [{top: {style: 'thin'}}, {}],
      alignment: [{horizontal: 'center'}, undefined],
      protection: [{locked: false}],
    });
    const names = Object.keys(pool());
    const run = (lib, seed, check) => {
      let state = seed;
      const int = max => {
        state = (state * 1103515245 + 12345) % 2147483648;
        return Math.floor((state / 2147483648) * max);
      };
      const values = pool();
      const ws = new lib.Workbook().addWorksheet('a');
      const cell = () => ws.getCell(1 + int(6), 1 + int(4));
      const pick = () => {
        const name = names[int(names.length)];
        return [name, values[name][int(values[name].length)]];
      };
      const change = (target, [name, value]) => {
        target[name] = value;
      };
      const steps = [
        () => change(cell(), pick()),
        () => change(cell(), pick()),
        () => {
          // the usual program: the same steps for all the cells of a column
          const c = 1 + int(4);
          const some = [pick(), pick(), pick()];
          for (let r = 1; r <= 6; r++) some.forEach(one => change(ws.getCell(r, c), one));
        },
        () => change(cell(), ['font', {size: int(3)}]),
        () => change(cell().style, pick()),
        () => {
          cell().style = cell().style;
        },
        () => {
          cell().style = {numFmt: '0'};
        },
        () => {
          // in all the cells that have this object
          const {font} = cell();
          if (font) font.size = int(20);
        },
        () => change(ws.getRow(1 + int(6)), pick()),
        () => change(ws.getColumn(1 + int(4)), pick()),
        () => ws.addRow([1, 'a', null, true]),
        () => ws.spliceRows(1 + int(4), 1, [2, 'b']),
      ];
      for (let i = 0; i < 40; i++) {
        steps[int(steps.length)]();
        if (i % 5 === 4) {
          const all = [];
          // `style` itself may give the cell an object of its own, so not each time
          for (let r = 1; r <= 7; r++) {
            for (let c = 1; c <= 4; c++) {
              const one = ws.getCell(r, c);
              all.push(i % 10 === 9 ? Object.assign({}, one.style) : names.map(name => one[name]));
            }
          }
          check(JSON.parse(JSON.stringify(all, (key, value) => (value === undefined ? 'undefined' : value))), i);
        }
      }
    };
    for (let seed = 1; seed <= 400; seed++) {
      const expected = [];
      run(Original, seed, all => expected.push(all));
      run(ExcelJS, seed, (all, i) => {
        expect(all, `seed ${seed}, step ${i}`).to.deep.equal(expected.shift());
      });
    }
  });

  it('share the style of merged cells', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    ws.addRow(['title']);
    ws.mergeCells('A1:C1');
    ws.getCell('A1').border = {top: {style: 'thin'}};
    expect(ws.getCell('C1').border).to.deep.equal({top: {style: 'thin'}});
  });

  it('make the style of a row when somebody asks for it, and then keep that one', async () => {
    const book = Library => {
      const workbook = new Library.Workbook();
      const ws = workbook.addWorksheet('a');
      const seen = [];
      for (let i = 0; i < 4; i++) ws.addRow([i, new Date(1e12)]);
      const {style} = ws.getRow(1);
      seen.push({...style}, ws.getRow(1).style === style);
      style.font = {bold: true};
      seen.push(ws.getRow(1).font, ws.getRow(1).getCell(1).font);
      // new cells have it, and the ones that were there do not
      ws.getRow(1).getCell(4).value = 'new';
      seen.push(ws.getRow(1).getCell(4).style);
      // a date that has the same object as a row without a style
      ws.getRow(2).getCell(2).style = ws.getRow(2).style;
      ws.getRow(3).style = {numFmt: '0.0'};
      ws.duplicateRow(3, 1, true);
      ws.getRow(6).values = ['after'];
      ws.spliceRows(1, 0, ['first']);
      ws.eachRow(row => seen.push({...row.style}, row.model.style));
      return {workbook, seen};
    };
    const mine = book(ExcelJS);
    const other = book(Original);
    expect(mine.seen).to.deep.equal(other.seen);
    const cellsOf = async ({workbook}) => {
      const again = new Original.Workbook();
      await again.xlsx.load(await workbook.xlsx.writeBuffer());
      const all = [];
      again.worksheets[0].eachRow(row => {
        all.push(row.style);
        row.eachCell(cell => all.push(cell.address, cell.value, cell.style));
      });
      return all;
    };
    expect(await cellsOf(mine)).to.deep.equal(await cellsOf(other));
  });

  it('do not make cells for plain values', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    const row = ws.addRow([1, 'a', true, new Date(), null]);
    row.font = {bold: true};
    expect(row.values.length).to.equal(5);
    expect(row._slots.some(slot => slot instanceof Object && !(slot instanceof Date))).to.equal(false);
  });
});
