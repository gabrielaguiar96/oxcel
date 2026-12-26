// What moves when rows, columns or cells come and go. The model here is a plain table, and knows
// nothing of how the library does it.
const {random} = require('./random-sheet');
const {load, partOf, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');
const colCache = verquire('utils/col-cache');

const sheet = (rows = []) => {
  const worksheet = new ExcelJS.Workbook().addWorksheet('S');
  worksheet.addRows(rows);
  return worksheet;
};
const addressOf = (row, column) => colCache.encodeAddress(row, column);
const rangeOf = (top, left, bottom, right) => `${addressOf(top, left)}:${addressOf(bottom, right)}`;

// ---------------------------------------------------------------------------
// The table: rows of {cells, height, hidden}, and a cell is {value, note, name, merge}
const tableOf = (rows, columns) =>
  Array.from({length: rows}, (_r, r) => ({
    height: 10 + r,
    hidden: r % 4 === 3,
    cells: Array.from({length: columns}, (_c, c) => ({value: `${r}-${c}`})),
  }));

const cutTable = (table, start, removed, added) => {
  const width = table.length ? table[0].cells.length : 0;
  // a cell that gets another value has its name still
  const nameOf = (r, c) => (r < removed && table[start - 1 + r] ? table[start - 1 + r].cells[c].name : undefined);
  const rows = added.map((values, r) => ({
    cells: Array.from({length: width}, (_c, c) => {
      const cell = {value: values[c] === undefined ? null : values[c]};
      if (nameOf(r, c)) cell.name = nameOf(r, c);
      return cell;
    }),
  }));
  table.splice(start - 1, removed, ...rows);
};

const turn = table => {
  const width = Math.max(0, ...table.map(row => row.cells.length));
  return Array.from({length: width}, (_c, c) => ({cells: table.map(row => row.cells[c])}));
};

// a merge is an object that its cells share. What it covers after a change is all between the
// first and the last cell that are left
const mergesOf = table => {
  const all = new Map();
  table.forEach((row, r) =>
    row.cells.forEach(({merge}, c) => {
      if (!merge) return;
      const box = all.get(merge) || {top: r, left: c, bottom: r, right: c};
      all.set(merge, {top: Math.min(box.top, r), left: Math.min(box.left, c), bottom: Math.max(box.bottom, r), right: Math.max(box.right, c)});
    })
  );
  const list = [];
  all.forEach(({top, left, bottom, right}, merge) => {
    for (let r = top; r <= bottom; r++) {
      for (let c = left; c <= right; c++) table[r].cells[c] = {value: null, name: table[r].cells[c].name, merge};
    }
    Object.assign(table[top].cells[left], {value: merge.value, note: merge.note});
    if (top === bottom && left === right) delete table[top].cells[left].merge;
    else list.push(rangeOf(top + 1, left + 1, bottom + 1, right + 1));
  });
  return list.sort();
};

const seen = worksheet => {
  const rows = [];
  for (let r = 1; r <= worksheet.rowCount; r++) {
    const row = worksheet.getRow(r);
    rows.push({
      height: row.height,
      hidden: row.hidden,
      cells: Array.from({length: 7}, (_c, c) => {
        const cell = row.getCell(c + 1);
        const isChild = cell.master !== cell;
        return [isChild ? null : cell.value, cell.note, cell.names.join(), cell.address];
      }),
    });
  }
  return {rows, merges: [...worksheet.model.merges].sort()};
};

const expected = table => {
  const merges = mergesOf(table);
  return {
    merges,
    rows: table.map((row, r) => ({
      height: row.height,
      hidden: !!row.hidden,
      cells: row.cells.map((cell, c) => [cell.value, cell.note, cell.name || '', addressOf(r + 1, c + 1)]),
    })),
  };
};

const change = (worksheet, table, r) => {
  const int = max => Math.floor(r() * max);
  const start = 1 + int(9);
  const removed = int(4);
  const added = Array.from({length: int(3)}, (_k, k) => [`new ${k}`, undefined, 0, false]);
  if (r() < 0.6) {
    worksheet.spliceRows(start, removed, ...added);
    while (added.length && table.length < start - 1) cutTable(table, table.length + 1, 0, [[]]);
    cutTable(table, start, removed, added);
    return `rows ${start}, ${removed}, ${added.length}`;
  }
  const column = 1 + int(5);
  // the table has 7 columns before and after
  const some = Array.from({length: removed}, () => ['x', undefined, 0]);
  worksheet.spliceColumns(column, removed, ...some);
  const turned = turn(table);
  cutTable(turned, column, removed, some);
  turn(turned).forEach((row, i) => {
    table[i].cells = row.cells.slice(0, 7);
  });
  return `columns ${column}, ${removed}`;
};

describe('splice', () => {
  it('moves values, notes, names, heights and merges like a plain table', () => {
    for (let seed = 1; seed <= 400; seed++) {
      const r = random(seed);
      const int = max => Math.floor(r() * max);
      const table = tableOf(12, 7);
      const worksheet = sheet(table.map(row => row.cells.map(({value}) => value)));
      table.forEach((row, i) => Object.assign(worksheet.getRow(i + 1), {height: row.height, hidden: row.hidden}));
      for (let i = 0; i < 4; i++) {
        const [top, left] = [int(12), int(7)];
        table[top].cells[left].note = `note ${i}`;
        worksheet.getCell(top + 1, left + 1).note = `note ${i}`;
        const [row, column] = [int(12), int(7)];
        table[row].cells[column].name = `name${i}`;
        worksheet.getCell(row + 1, column + 1).name = `name${i}`;
      }
      for (let i = 0; i < 5; i++) {
        const [top, left] = [int(10), int(5)];
        const [bottom, right] = [top + int(3), left + int(3)];
        const cells = [];
        for (let y = top; y <= bottom; y++) for (let x = left; x <= right; x++) cells.push(table[y].cells[x]);
        if (cells.length > 1 && !cells.some(cell => cell.merge)) {
          const merge = {value: cells[0].value, note: cells[0].note};
          cells.forEach(cell => {
            cell.merge = merge;
            delete cell.note;
          });
          for (let y = top; y <= bottom; y++) for (let x = left; x <= right; x++) worksheet.getCell(y + 1, x + 1)._comment = y === top && x === left ? worksheet.getCell(y + 1, x + 1)._comment : undefined;
          worksheet.mergeCells(top + 1, left + 1, bottom + 1, right + 1);
        }
      }
      expect(seen(worksheet), `seed ${seed}, before`).to.deep.equal(expected(table));
      const steps = [];
      for (let i = 0; i < 3; i++) {
        steps.push(change(worksheet, table, r));
        expect(seen(worksheet), `seed ${seed}: ${steps.join('; ')}`).to.deep.equal(expected(table));
      }
    }
  });

  it('removes the rows at the end, however many', () => {
    [[3, 200, 33], [3, 231, 2], [3, 1000, 2], [233, 1, 232], [1, 233, 0], [1, 1, 232], [200, undefined, 233], [240, 5, 233]].forEach(([start, count, left]) => {
      const worksheet = sheet(Array.from({length: 233}, (_k, i) => [i + 1]));
      worksheet.spliceRows(start, count);
      expect(worksheet.rowCount, `${start}, ${count}`).to.equal(left);
      expect(worksheet.actualRowCount).to.equal(left);
      expect(worksheet.lastRow && worksheet.lastRow.number).to.equal(left || undefined);
      worksheet.addRow(['next']);
      expect(worksheet.getRow(left + 1).getCell(1).value).to.equal('next');
    });
  });

  it('removes the columns at the end, with their keys', () => {
    const worksheet = sheet();
    worksheet.columns = ['a', 'b', 'c', 'd', 'e'].map((key, i) => ({key, header: `Head ${key}`, width: 10 + i}));
    worksheet.addRow([1, 2, 3, 4, 5]);
    worksheet.spliceColumns(2, 2);
    expect(worksheet.columnCount).to.equal(3);
    expect(worksheet.columns.map(({key, header, width}) => [key, header, width])).to.deep.equal([
      ['a', 'Head a', 10],
      ['d', 'Head d', 13],
      ['e', 'Head e', 14],
    ]);
    expect(worksheet.getRow(1).values.slice(1)).to.deep.equal(['Head a', 'Head d', 'Head e']);
    worksheet.addRow({a: 'x', b: 'gone', d: 'y', e: 'z'});
    expect(worksheet.getRow(3).values.slice(1)).to.deep.equal(['x', 'y', 'z']);
    worksheet.spliceColumns(1, 1);
    expect(worksheet.getColumn('d').number).to.equal(1);
  });

  it('keeps all the values of a new column', () => {
    const worksheet = sheet([[1, 2]]);
    worksheet.spliceColumns(2, 0, [0, false, '', 'more']);
    expect(worksheet.getSheetValues().slice(1).map(row => [row[1], row[2], row[3]])).to.deep.equal([
      [1, 0, 2],
      [undefined, false, undefined],
      [undefined, '', undefined],
      [undefined, 'more', undefined],
    ]);
    const empty = sheet();
    empty.spliceColumns(1, 1);
    expect(empty.columnCount).to.equal(0);
  });

  it('refuses to push values out of the sheet', () => {
    const worksheet = sheet([[1]]);
    worksheet.getCell('XFD1').value = 'last';
    expect(() => worksheet.spliceColumns(1, 0, ['x'])).to.throw('the last columns of the sheet have values');
    expect(worksheet.getCell('XFD1').value).to.equal('last');
    worksheet.getCell('XFD1').value = null;
    worksheet.spliceColumns(1, 0, ['x']);
    expect(worksheet.columns.length).to.equal(16384);
    expect(() => worksheet.spliceRows(0, 1)).to.throw('Cannot splice at row 0');
  });

  it('can merge again after an insert', async () => {
    const worksheet = sheet([['head'], ['x'], ['total', null, null]]);
    worksheet.mergeCells('A3:C3');
    worksheet.insertRow(2, ['new']);
    expect(worksheet.model.merges).to.deep.equal(['A4:C4']);
    worksheet.mergeCells('A3:C3');
    worksheet.spliceRows(1, 1);
    const xml = await partOf(worksheet.workbook, SHEET);
    expect(xml).to.contain('<mergeCells count="2"><mergeCell ref="A2:C2"/><mergeCell ref="A3:C3"/></mergeCells>');
    const again = (await load(await worksheet.workbook.xlsx.writeBuffer())).getWorksheet('S');
    expect(again.getCell('C3').master.address).to.equal('A3');
    expect(again.getCell('A3').value).to.equal('total');
  });

  it('knows where all the merges are after they move', () => {
    const worksheet = sheet(Array.from({length: 60}, (_, i) => [i, i, i, i]));
    for (let row = 3; row < 60; row += 3) worksheet.mergeCells(row, 1, row + 1, 2);
    worksheet.insertRow(2, ['new']);
    worksheet.spliceRows(1, 1);
    worksheet.insertRows(1, [['a'], ['b']]);
    for (let row = 5; row < 62; row += 3) {
      const at = address => worksheet.getCell(address);
      expect(at(`B${row + 1}`).master).to.equal(at(`A${row}`));
      expect(at(`B${row + 1}`).model.master).to.equal(`A${row}`);
      expect(at(`B${row + 1}`).value).to.equal(row - 3);
      expect(() => worksheet.mergeCells(row + 1, 2, row + 2, 3)).to.throw('already merged');
    }
    worksheet.unMergeCells('B6');
    expect(worksheet.getCell('A5').isMerged).to.equal(false);
    expect(worksheet.getCell('A8').isMerged).to.equal(true);
    worksheet.mergeCells('B6:C6');
    expect(worksheet.model.merges).to.include('B6:C6').and.not.include('A5:B6');
  });

  it('knows the merges that go over the end of a block, also with a very big one', () => {
    const worksheet = sheet(Array.from({length: 70}, (_, i) => [i, i]));
    worksheet.mergeCells('J1:Z1048576');
    worksheet.mergeCells('A63:B63');
    worksheet.mergeCells('D20:E70');
    expect(() => worksheet.mergeCells('B63:C63')).to.throw('already merged');
    const link = {text: 'x', hyperlink: 'http://a.b'};
    worksheet.insertRow(30, [link, {richText: [{text: 'y'}]}, null, null, null, null, null, null, null, link]);
    expect(worksheet.model.merges).to.have.members(['J1:Z1048576', 'A64:B64', 'D20:E71']);
    expect(() => worksheet.mergeCells('B64:C64')).to.throw('already merged');
    expect(() => worksheet.mergeCells('E71:F71')).to.throw('already merged');
    worksheet.mergeCells('A63:B63');
    worksheet.unMergeCells('A64');
    expect(worksheet.model.merges).to.have.members(['J1:Z1048576', 'A63:B63', 'D20:E71']);
    worksheet.spliceRows(1, 2);
    expect(worksheet.model.merges).to.have.members(['J1:Z1048574', 'A61:B61', 'D18:E69']);
    worksheet.unMergeCells('A61');
    worksheet.mergeCells('A61:C61');
  });

  it('leaves nothing in the rows that somebody still has', () => {
    const worksheet = sheet([['a'], ['b'], ['c'], ['d'], ['e']]);
    const all = [1, 2, 3, 4, 5].map(row => worksheet.getRow(row));
    worksheet.spliceRows(2, 2);
    expect(all.map(row => row.getCell(1).value)).to.deep.equal(['a', 'd', 'e', null, null]);
    all[3].getCell(1).value = 'x';
    all[4].getCell(2).value = 'y';
    expect(worksheet.getColumn(1).values.slice(1)).to.deep.equal(['a', 'd', 'e']);
    // with a hole among them
    const other = sheet([['a'], ['b']]);
    other.getRow(5).getCell(1).value = 'e';
    const [second, fifth] = [other.getRow(2), other.getRow(5)];
    other.spliceRows(1, 1);
    second.getCell(1).value = 'x';
    fifth.getCell(1).value = 'y';
    expect([1, 2, 3, 4].map(row => other.getCell(row, 1).value)).to.deep.equal(['b', null, null, 'e']);
    other.insertRows(1, [['n'], ['m']]);
    expect([1, 2, 3, 4, 5, 6].map(row => other.getCell(row, 1).value)).to.deep.equal(['n', 'm', 'b', null, null, 'e']);
  });

  it('leaves no height in the rows that come in', () => {
    const worksheet = sheet([['a'], ['b'], ['c']]);
    worksheet.getRow(1).height = 40;
    worksheet.getRow(3).height = 0;
    worksheet.insertRow(1, ['new']);
    expect([1, 2, 3, 4].map(row => worksheet.getRow(row).height)).to.deep.equal([undefined, 40, undefined, 0]);
    worksheet.spliceRows(2, 1);
    expect([1, 2, 3, 4].map(row => worksheet.getRow(row).height)).to.deep.equal([undefined, undefined, 0, undefined]);
    expect(worksheet.model.rows.map(({height}) => height)).to.deep.equal([undefined, undefined, 0]);
  });

  it('gives the cells that come into a merge its style, and leaves that of the others', () => {
    const worksheet = sheet([['a'], ['b'], ['c']]);
    worksheet.mergeCells('A1:A3');
    worksheet.getCell('A1').style = {font: {bold: true}};
    worksheet.getCell('A3').style = {font: {italic: true}};
    worksheet.insertRow(3, ['lost', 'kept']);
    expect(worksheet.model.merges).to.deep.equal(['A1:A4']);
    expect(worksheet.getCell('A3').font).to.deep.equal({bold: true});
    expect(worksheet.getCell('A4').font).to.deep.equal({italic: true});
    expect(worksheet.getCell('A3').value).to.equal('a');
    expect(worksheet.getCell('B3').value).to.equal('kept');
  });

  it('moves a very big merge without its cells', () => {
    const worksheet = sheet([[1], [2]]);
    worksheet.mergeCells('B2:XFD1048576');
    worksheet.getCell('D9');
    worksheet.insertRow(1, ['new']);
    expect(worksheet.model.merges).to.deep.equal(['B3:XFD1048576']);
    expect(worksheet.getCell('D10').master.address).to.equal('B3');
    expect(worksheet.getCell('E5').master.address).to.equal('B3');
    worksheet.spliceColumns(2, 1);
    expect(worksheet.model.merges).to.deep.equal(['B3:XFC1048576']);
    worksheet.unMergeCells('C5');
    expect(worksheet.getCell('D10').isMerged).to.equal(false);
    expect(worksheet.getCell('B3').isMerged).to.equal(false);
  });

  it('moves the merges and notes of one row with row.splice', () => {
    const worksheet = sheet([['a', 'b', 'c', 'd', 'e'], ['f', 'g', 'h', 'i', 'j']]);
    worksheet.mergeCells('C1:D1');
    worksheet.mergeCells('A2:B2');
    worksheet.getCell('E1').note = 'note';
    worksheet.getRow(1).splice(2, 1);
    expect(worksheet.model.merges).to.deep.equal(['B1:C1', 'A2:B2']);
    expect(worksheet.getRow(1).values.slice(1)).to.deep.equal(['a', 'c', 'c', 'e']);
    expect(worksheet.getCell('D1').note).to.equal('note');
    expect(worksheet.getRow(1).cellCount).to.equal(4);
    // a merge of two rows cannot stay if only one of them moves
    worksheet.unMergeCells('A1:E2');
    worksheet.mergeCells('B1:C2');
    worksheet.getRow(2).splice(1, 0, 'x');
    expect(worksheet.model.merges).to.deep.equal([]);
    expect(worksheet.getRow(2).values.slice(1, 3)).to.deep.equal(['x', 'f']);
  });

  it('moves the page breaks with the rows', () => {
    const worksheet = sheet([[1], [2], [3], [4]]);
    [1, 2, 4].forEach(n => worksheet.getRow(n).addPageBreak());
    worksheet.spliceRows(2, 1, ['x'], ['y'], ['z']);
    expect(worksheet.rowBreaks.map(({id}) => id)).to.deep.equal([1, 6]);
  });
});

describe('shared formulas', () => {
  const shared = () => {
    const worksheet = sheet([[1], [2], [3], [4], [5]]);
    worksheet.fillFormula('B1:C5', 'A1*2', (row, col) => row * col);
    return worksheet;
  };
  const formulas = worksheet =>
    Array.from({length: worksheet.rowCount}, (_k, i) => ['B', 'C', 'D'].map(c => worksheet.getCell(c + (i + 1)).formula));
  const written = async worksheet =>
    formulas((await load(await worksheet.workbook.xlsx.writeBuffer())).getWorksheet('S'));

  it('can be written after any splice', async () => {
    const changes = {
      'without the first row': [ws => ws.spliceRows(1, 1), [['A1*2', 'B1*2'], ['A2*2', 'B2*2'], ['A3*2', 'B3*2'], ['A4*2', 'B4*2']]],
      'with a new row': [ws => ws.insertRow(3, ['x']), [['A1*2', 'B1*2'], ['A2*2', 'B2*2'], [undefined, undefined], ['A4*2', 'B4*2'], ['A5*2', 'B5*2'], ['A6*2', 'B6*2']]],
      'without the first column of it': [ws => ws.spliceColumns(2, 1), [['A1*2'], ['A2*2'], ['A3*2'], ['A4*2'], ['A5*2']]],
      'with one cell less': [ws => ws.getRow(1).splice(2, 1), [['A1*2'], ['A2*2', 'B2*2'], ['A3*2', 'B3*2'], ['A4*2', 'B4*2'], ['A5*2', 'B5*2']]],
    };
    for (const name of Object.keys(changes)) {
      const [work, result] = changes[name];
      const worksheet = shared();
      work(worksheet);
      const all = result.map(row => [...row, undefined, undefined, undefined].slice(0, 3));
      expect(formulas(worksheet), name).to.deep.equal(all);
      expect(await written(worksheet), name).to.deep.equal(all);
    }
  });

  it('stay in the other cells if the first one gets another value', async () => {
    const works = [
      ws => {
        ws.getCell('B1').value = 7;
      },
      ws => {
        ws.getRow(1).values = [1];
      },
      ws => ws.mergeCells('A1:B1'),
    ];
    for (const work of works) {
      const worksheet = shared();
      work(worksheet);
      expect(worksheet.getCell('B3').formula).to.equal('A3*2');
      expect(worksheet.getCell('B3').result).to.equal(6);
      expect((await written(worksheet))[4]).to.deep.equal(['A5*2', 'B5*2', undefined]);
    }
    const worksheet = shared();
    worksheet.getCell('B1').value = {...worksheet.getCell('B1').value, formula: 'A1*3'};
    expect(worksheet.getCell('C2').formula).to.equal('B2*3');
  });

  it('move with the rows of a file too', async () => {
    const file = await shared().workbook.xlsx.writeBuffer();
    const worksheet = (await load(file)).getWorksheet('S');
    worksheet.getCell('B1').value = null;
    worksheet.spliceRows(2, 1);
    // these are formulas of their own now, and a splice does not change those
    expect((await written(worksheet)).slice(1, 3)).to.deep.equal([['A3*2', 'B3*2', undefined], ['A4*2', 'B4*2', undefined]]);
  });

  it('have one first cell after duplicateRow', async () => {
    const worksheet = shared();
    worksheet.getCell('D1').value = {formula: 'SUM(A1:C1)', shareType: 'array', ref: 'D1', result: 1};
    worksheet.duplicateRow(1, 2, true);
    const xml = await partOf(worksheet.workbook, SHEET);
    expect(xml.match(/t="shared" ref/g)).to.have.length(1);
    expect(xml.match(/t="array" ref="[^"]*/g)).to.deep.equal(['t="array" ref="D1', 't="array" ref="D2', 't="array" ref="D3']);
    expect(worksheet.getCell('B2').formula).to.equal('A1*2');
    expect(worksheet.getCell('B7').formula).to.equal('A7*2');
  });
});

describe('duplicateRow of a row without cells', () => {
  const oneAndFive = () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.getCell('A1').value = 1;
    worksheet.getCell('A5').value = 5;
    return worksheet;
  };

  it('puts empty rows below it', () => {
    const worksheet = oneAndFive();
    worksheet.duplicateRow(3, 2, true);
    expect(worksheet.getCell('A5').value).to.equal(null);
    expect(worksheet.getCell('A7').value).to.equal(5);
  });

  it('makes the next ones empty without insert', () => {
    const worksheet = oneAndFive();
    worksheet.duplicateRow(4, 1, false);
    expect(worksheet.getCell('A5').value).to.equal(null);
    expect(worksheet.getCell('A1').value).to.equal(1);
  });

  it('is no error after the last row', () => {
    const worksheet = oneAndFive();
    worksheet.duplicateRow(9, 2, true);
    expect(worksheet.getCell('A5').value).to.equal(5);
    expect(worksheet.actualRowCount).to.equal(2);
  });
});
