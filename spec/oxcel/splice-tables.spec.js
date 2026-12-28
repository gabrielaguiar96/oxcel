// Tables when the rows and columns of their sheet come and go
const {TABLE, load, xmlOf} = require('./patch');
const {random} = require('./random-sheet');

const ExcelJS = verquire('exceljs');

// B2:D5, or to D6 with totals
const make = (options = {}) => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('S');
  worksheet.addTable({
    name: 'Sales',
    ref: 'B2',
    columns: [
      {name: 'a', filterButton: true},
      {name: 'b', filterButton: true, totalsRowFunction: 'sum'},
      {name: 'c', filterButton: true},
    ],
    rows: [
      ['x', 1, 10],
      ['y', 2, 20],
      ['z', 3, 30],
    ],
    ...options,
  });
  return {workbook, worksheet, table: worksheet.getTable('Sales')};
};
// as made, and as a file that was read
const KINDS = {
  'of addTable': make,
  'of a file': async options => {
    const workbook = await load(await make(options).workbook.xlsx.writeBuffer());
    const worksheet = workbook.getWorksheet('S');
    return {workbook, worksheet, table: worksheet.getTable('Sales')};
  },
};

// what the file says, and if the header is what the cells say
const check = async (workbook, ref, names, filterRef = ref) => {
  const buffer = await workbook.xlsx.writeBuffer();
  const xml = await xmlOf(buffer, TABLE);
  expect(xml).to.contain(` ref="${ref}"`);
  expect(xml).to.contain(`<autoFilter ref="${filterRef}"`);
  expect([...xml.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map(match => match[1])).to.deep.equal(names);
  const worksheet = (await load(buffer)).getWorksheet('S');
  const [, column, row] = /^([A-Z]+)(\d+)/.exec(ref);
  const first = worksheet.getColumn(column).number;
  expect(names.map((_, j) => worksheet.getCell(+row, first + j).value)).to.deep.equal(names);
  return worksheet.getTable('Sales');
};

const NAMES = ['a', 'b', 'c'];

describe('the tables of a sheet', () => {
  Object.keys(KINDS).forEach(kind => {
    const start = KINDS[kind];
    describe(kind, () => {
      it('go with what comes before them', async () => {
        const {workbook, worksheet, table} = await start();
        worksheet.insertRows(1, [['1'], ['2']]);
        worksheet.insertRow(4, ['the header is at 4 now']);
        worksheet.spliceColumns(1, 0, [], []);
        await check(workbook, 'D5:F8', NAMES);
        worksheet.spliceRows(1, 3);
        worksheet.spliceColumns(2, 1);
        await check(workbook, 'C2:E5', NAMES);
        expect(table.ref).to.equal('C2');
        // and they still take changes
        table.addRow(['w', 4, 40]);
        table.commit();
        await check(workbook, 'C2:E6', NAMES);
        expect(worksheet.getRow(6).values).to.deep.equal([, , , 'w', 4, 40]);
        expect(worksheet.getRow(5).values).to.deep.equal([, , , 'z', 3, 30]);
      });

      it('get the rows that come in them, and lose others', async () => {
        const {workbook, worksheet, table} = await start({totalsRow: true});
        worksheet.insertRow(3, ['A', 'first', 0, 5]);
        worksheet.insertRow(7, ['A', 'last', 4, 50]);
        worksheet.insertRow(9, ['below']);
        await check(workbook, 'B2:D8', NAMES, 'B2:D7');
        expect(table.rows).to.deep.equal([['first', 0, 5], ['x', 1, 10], ['y', 2, 20], ['z', 3, 30], ['last', 4, 50]]);
        worksheet.spliceRows(4, 2);
        expect(table.rows).to.deep.equal([['first', 0, 5], ['z', 3, 30], ['last', 4, 50]]);
        // the rows get other values
        worksheet.spliceRows(4, 1, ['A', 'other', 7, 70], ['A', 'new', 8, 80]);
        expect(table.rows).to.deep.equal([['first', 0, 5], ['other', 7, 70], ['new', 8, 80], ['last', 4, 50]]);
        const again = await check(workbook, 'B2:D7', NAMES, 'B2:D6');
        expect(again.rows.map(row => row[0])).to.deep.equal(['first', 'other', 'new', 'last']);
        // the row of totals
        worksheet.spliceRows(7, 1);
        expect(table.totalsRow).to.equal(false);
        await check(workbook, 'B2:D6', NAMES);
        expect(worksheet.getCell('A7').value).to.equal('below');
      });

      it('get the columns that come in them, and lose others', async () => {
        const {workbook, worksheet, table} = await start();
        worksheet.getCell('Z99').value = 'end';
        worksheet.spliceColumns(3, 0, [, 'B', 5, 6, 7], [], [, 12, 'x']);
        await check(workbook, 'B2:G5', ['a', 'B2', 'Column1', '12', 'b', 'c']);
        expect(table.rows[0]).to.deep.equal(['x', 5, null, 'x', 1, 10]);
        worksheet.spliceColumns(3, 4);
        await check(workbook, 'B2:C5', ['a', 'c']);
        expect(table.rows).to.deep.equal([['x', 10], ['y', 20], ['z', 30]]);
        worksheet.spliceColumns(2, 1);
        await check(workbook, 'B2:B5', ['c']);
        // the column has other values
        worksheet.spliceColumns(2, 1, [, 'd', 1, 2, 3]);
        await check(workbook, 'B2:B5', ['d']);
        table.addRow([4]);
        table.commit();
        expect(worksheet.getColumn(2).values).to.deep.equal([, , 'd', 1, 2, 3, 4]);
        worksheet.spliceColumns(1, 2);
        expect(worksheet.getTables()).to.deep.equal([]);
      });

      it('take the names of the columns from a new header', async () => {
        const {workbook, worksheet} = await start();
        worksheet.spliceRows(2, 1, ['A', 'b', 'B', undefined]);
        await check(workbook, 'B2:D5', ['b', 'B2', 'Column1']);
      });

      it('keep an empty row when they lose the data', async () => {
        const {workbook, worksheet, table} = await start();
        worksheet.getCell('A6').value = 'not in the columns of the table';
        worksheet.spliceRows(3, 3);
        await check(workbook, 'B2:D3', NAMES);
        expect(table.rows).to.deep.equal([]);
        table.addRow(['w', 4, 40]);
        table.commit();
        await check(workbook, 'B2:D3', NAMES);
        expect(worksheet.getRow(3).values).to.deep.equal([, 'not in the columns of the table', 'w', 4, 40]);
      });

      it('go away with all their rows, or stop what Excel does not do', async () => {
        const {workbook, worksheet} = await start({totalsRow: true});
        worksheet.getCell('B8').value = 'more';
        worksheet.getCell('A1').dataValidation = {type: 'whole', operator: 'equal', formulae: ['$B$8']};
        const before = await xmlOf(workbook, 'xl/worksheets/sheet1.xml');
        [
          [() => worksheet.spliceRows(2, 1), 'Cannot remove rows at 2: row 2 is the header of the table Sales'],
          [() => worksheet.spliceRows(1, 3), 'row 2 is the header'],
          [() => worksheet.spliceRows(1, 5), 'row 2 is the header'],
          // the row of totals would be next to the header
          [() => worksheet.spliceRows(3, 3), 'that is all the data of the table Sales'],
          [() => worksheet.spliceRows(3, 5), 'is not empty'],
        ].forEach(([change, message]) => expect(change).to.throw(message));
        expect(await xmlOf(workbook, 'xl/worksheets/sheet1.xml')).to.equal(before);
        worksheet.spliceRows(2, 5);
        expect(worksheet.getTables()).to.deep.equal([]);
        expect(worksheet.getCell('B3').value).to.equal('more');
      });

      it('write first what the user has changed in them', async () => {
        const {worksheet, table} = await start();
        table.addRow(['w', 4, 40]);
        worksheet.insertRow(1, ['x']);
        expect(table.rows).to.have.length(4);
        expect(worksheet.getCell('B7').value).to.equal('w');
      });

      it('move their formulas with workbook.moveFormulas', async () => {
        const {workbook, worksheet, table} = await start({totalsRow: true});
        workbook.moveFormulas = true;
        worksheet.getCell('Z99').value = 'end';
        table.getColumn(2).calculatedColumnFormula = '$G$1*2';
        table.addRow(['w', {formula: '$G$1', result: 3}, {formula: 'C6*2', result: 6}]);
        table.commit();
        const other = workbook.addWorksheet('Other');
        other.getCell('A1').value = {formula: 'SUM(Sales[a])+SUM(Sales[[#This Row],[a]:[b]])+Sales[c]&"Sales[a]"', result: 1};
        other.getCell('A2').value = {formula: 'ROWS(Sales)', result: 4};
        other.getCell('A3').value = {formula: 'Sales!A1+Sales(1)', result: 4};
        worksheet.insertRow(1, ['x']);
        expect(table.rows[3]).to.deep.equal(['w', {formula: '$G$2', result: 3}, {formula: 'C7*2', result: 6}]);
        expect(table.getColumn(2).calculatedColumnFormula).to.equal('$G$2*2');
        table.addRow(['v', 1, 2]);
        table.commit();
        expect(worksheet.getCell('D7').value).to.deep.equal({formula: 'C7*2', result: 6});
        worksheet.spliceColumns(2, 1);
        expect(other.getCell('A1').value).to.deep.equal({
          formula: 'SUM(#REF!)+SUM(Sales[[#This Row],[b]:[b]])+Sales[c]&"Sales[a]"',
        });
        // the table has another row
        expect(other.getCell('A2').value).to.deep.equal({formula: 'ROWS(Sales)'});
        worksheet.spliceRows(1, 10);
        expect(other.getCell('A2').value).to.deep.equal({formula: 'ROWS(#REF!)'});
        expect(other.getCell('A3').value).to.deep.equal({formula: 'Sales!A1+Sales(1)', result: 4});
      });
    });
  });

  Object.keys(KINDS).forEach(kind => {
    it(`follow with their formulas where nothing else moves: ${kind}`, async () => {
      const rows = [['x', 1, {formula: '$G$50', result: 5}]];
      const {workbook, worksheet, table} = await KINDS[kind]({rows});
      workbook.moveFormulas = true;
      table.getColumn(2).calculatedColumnFormula = 'S!$G$50*2';
      table.commit();
      const other = workbook.addWorksheet('Other');
      other.addTable({
        name: 'Two',
        ref: 'A1',
        columns: [{name: 'a', calculatedColumnFormula: 'S!$G$50+G50'}],
        rows: [[{formula: 'S!$G$50+G50', result: 5}]],
      });
      const two = other.getTable('Two');
      worksheet.insertRow(20, ['x']);
      // it is still to do if the option is off then
      workbook.moveFormulas = false;
      worksheet.insertRow(1, ['x']);
      expect(table.getColumn(2).calculatedColumnFormula).to.equal('S!$G$51*2');
      expect(two.getColumn(0).calculatedColumnFormula).to.equal('S!$G$51+G50');
      table.addRow(['y', 2, 3]);
      table.commit();
      two.addRow([1]);
      two.commit();
      expect(worksheet.getCell('D4').value).to.deep.equal({formula: '$G$51', result: 5});
      expect(other.getCell('A2').value).to.deep.equal({formula: 'S!$G$51+G50', result: 5});
    });

    [true, false].forEach(isOn => {
      it(`lose a column that others use, ${isOn ? 'with' : 'without'} the option: ${kind}`, async () => {
        const formula = 'Sales[[#This Row],[b]]*2';
        const columns = [{name: 'a'}, {name: 'b'}, {name: 'c', calculatedColumnFormula: formula}, {name: 'd'}];
        const list = [...columns];
        const {workbook, worksheet, table} = await KINDS[kind]({
          columns,
          rows: [['x', 1, {formula, result: 2}, 4], ['y', 2, {formula, result: 4}, 5]],
        });
        workbook.moveFormulas = isOn;
        worksheet.getCell('D3').font = {bold: true};
        worksheet.getCell('D4').note = 'note';
        worksheet.getCell('E3').value = {formula: 'D3', result: 2};
        worksheet.spliceColumns(3, 1);
        expect(columns).to.deep.equal(list);
        expect(table.getColumn(1).calculatedColumnFormula).to.equal('#REF!*2');
        table.addRow(['z', 1, 1]);
        table.commit();
        expect(worksheet.getCell('C3').font).to.deep.equal({bold: true});
        expect(worksheet.getCell('C4').note).to.equal('note');
        expect(worksheet.getCell('C4').formula).to.equal(isOn ? '#REF!*2' : formula);
        expect(worksheet.getCell('D5').value).to.equal(1);
      });
    });
  });

  it('do not go over the end of the sheet', () => {
    const {worksheet, table} = make({ref: 'B1048573'});
    expect(() => worksheet.insertRow(1, ['x'])).to.throw('there is no space for the table Sales at the end of the sheet');
    expect(worksheet.getCell('A1').value).to.equal(null);
    worksheet.spliceRows(1, 1);
    worksheet.insertRow(1, ['x']);
    expect(table.ref).to.equal('B1048573');
  });

  it('can be written after all kinds of changes, also if nothing is left below them', async () => {
    for (let seed = 1; seed <= 60; seed++) {
      const r = random(seed);
      const int = max => Math.floor(r() * max);
      const start = KINDS[seed % 2 ? 'of addTable' : 'of a file'];
      // eslint-disable-next-line no-await-in-loop
      const {workbook, worksheet} = await start({totalsRow: seed % 3 === 0});
      for (let i = 0; i < 8; i++) {
        const inserts = Array.from({length: int(3)}, (_, n) => Array.from({length: int(9)}, (__, j) => `${i}.${n}.${j}`));
        try {
          worksheet[int(2) ? 'spliceRows' : 'spliceColumns'](1 + int(7), int(9), ...inserts);
        } catch (error) {
          expect(error.message, `seed ${seed}`).to.contain('of the table Sales');
        }
        if (!int(4)) worksheet.addRow(['new', 'new', i]);
      }
      // eslint-disable-next-line no-await-in-loop
      const buffer = await workbook.xlsx.writeBuffer();
      // eslint-disable-next-line no-await-in-loop
      const again = (await load(buffer)).getWorksheet('S');
      again.getTables().forEach(({table}) => {
        const [first, last] = table.tableRef.split(':').map(address => again.getCell(address));
        const names = table.columns.map(({name}) => name);
        expect(names, `seed ${seed}`).to.deep.equal(
          names.map((_, j) => again.getCell(first.row, first.col + j).value)
        );
        expect(first.col + names.length - 1, `seed ${seed}`).to.equal(last.col);
        expect(new Set(names.map(name => name.toLowerCase())).size, `seed ${seed}`).to.equal(names.length);
        expect(last.row - first.row, `seed ${seed}`).to.be.above(table.totalsRow ? 1 : 0);
      });
    }
  });

  it('do not change the lists that two tables have', () => {
    const workbook = new ExcelJS.Workbook();
    const columns = [{name: 'a'}, {name: 'b'}];
    const rows = [[1, 2], [3, 4]];
    const [one, two] = ['One', 'Two'].map(name => {
      const worksheet = workbook.addWorksheet(name);
      worksheet.addTable({name, ref: 'A1', columns, rows});
      return worksheet;
    });
    one.insertRow(2, [5, 6]);
    one.spliceColumns(1, 1);
    expect([columns.length, rows.length]).to.deep.equal([2, 2]);
    expect(two.getTable('Two').rows).to.deep.equal([[1, 2], [3, 4]]);
    expect(one.getTable('One').rows).to.deep.equal([[6], [2], [4]]);
  });

  it('are what the cells say after many changes', async () => {
    for (let seed = 1; seed <= 60; seed++) {
      const r = random(seed);
      const int = max => Math.floor(r() * max);
      const start = KINDS[seed % 2 ? 'of addTable' : 'of a file'];
      // eslint-disable-next-line no-await-in-loop
      const {workbook, worksheet, table} = await start({totalsRow: seed % 3 === 0});
      workbook.moveFormulas = seed % 5 === 0;
      worksheet.getCell('BZ99').value = 'end';
      let isThere = true;
      for (let i = 0; i < 12 && isThere; i++) {
        const before = JSON.stringify([worksheet.getSheetValues(), table.table.tableRef, table.columns]);
        const inserts = Array.from({length: int(3)}, (_, n) => Array.from({length: int(9)}, (__, j) => `${i}.${n}.${j}`));
        const name = int(2) ? 'spliceRows' : 'spliceColumns';
        try {
          worksheet[name](1 + int(9), int(3), ...inserts);
        } catch (error) {
          expect(error.message, `seed ${seed}`).to.contain('of the table Sales');
          expect(JSON.stringify([worksheet.getSheetValues(), table.table.tableRef, table.columns])).to.equal(before);
        }
        isThere = !!worksheet.getTable('Sales');
      }
      if (isThere) {
        const {headerRow, totalsRow, tableRef, columns} = table.table;
        const [first, last] = tableRef.split(':').map(address => worksheet.getCell(address));
        const width = last.col - first.col + 1;
        const read = row => Array.from({length: width}, (_, j) => worksheet.getCell(row, first.col + j).value);
        expect(columns.map(column => column.name), `seed ${seed}`).to.deep.equal(read(first.row));
        expect(new Set(columns.map(column => column.name.toLowerCase())).size).to.equal(width);
        const {rows} = table;
        const data = [];
        for (let row = first.row + (headerRow ? 1 : 0); row <= last.row - (totalsRow ? 1 : 0); row++) data.push(read(row));
        expect(data.length).to.be.above(0);
        const isEmpty = data.length === 1 && data[0].every(value => value === null);
        const clean = list => list.map(row => row.map(value => (value === undefined ? null : value)));
        expect(clean(rows.length || !isEmpty ? rows : data), `seed ${seed}`).to.deep.equal(clean(data));
        expect(table.ref).to.equal(first.address);
        // and it still writes itself where it is
        const place = first.row + (headerRow ? 1 : 0) + rows.length;
        table.addRow(Array(width).fill('new'));
        let isFree = true;
        for (let j = 0; j < width; j++) {
          const {value} = worksheet.getCell(last.row + 1, first.col + j);
          if (value !== null) isFree = false;
        }
        if (isFree) {
          table.commit();
          expect(read(place), `seed ${seed}`).to.deep.equal(Array(width).fill('new'));
        }
      }
    }
  });

  it('take no time with a formula made to be slow', () => {
    const {workbook, worksheet} = make();
    workbook.moveFormulas = true;
    const formulas = ['Sales[', '[', 'Sales[[a],', 'Sales[a]+', '\'', 'a'].map(part => part.repeat(20000));
    formulas.forEach((formula, i) => {
      worksheet.getCell(9 + i, 9).value = {formula};
    });
    const before = Date.now();
    worksheet.spliceColumns(2, 1);
    expect(Date.now() - before).to.be.below(1000);
    expect(worksheet.getCell('H12').formula.startsWith('#REF!+#REF!+')).to.equal(true);
  });
});
