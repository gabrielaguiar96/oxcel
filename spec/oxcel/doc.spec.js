// The compact rows must behave like the rows of the original ExcelJS.
const Original = require('exceljs-original');

const ExcelJS = verquire('exceljs');

// everything a user can see in a sheet
const snapshot = ws => {
  const {model} = ws;
  return JSON.parse(
    JSON.stringify({
      model,
      values: ws.getSheetValues(),
      counts: [ws.rowCount, ws.actualRowCount, ws.columnCount, ws.actualColumnCount],
      dimensions: ws.dimensions.model,
      columns: (ws.columns || []).map(c => c.values),
    })
  );
};

const random = seed => () => {
  seed = (seed * 1103515245 + 12345) % 2147483648;
  return seed / 2147483648;
};

const FONTS = [{bold: true}, {italic: true, size: 9}, {name: 'Arial'}];
const FILL = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFF0000'}};
const BORDER = {top: {style: 'thin'}};

// one list of random operations, to run on both libraries
const operations = (seed, n) => {
  const r = random(seed);
  const int = max => Math.floor(r() * max);
  const value = () =>
    [
      () => int(1000) / 4,
      () => `text ${int(9)}`,
      () => r() > 0.5,
      () => null,
      () => undefined,
      () => '',
      () => 0,
      () => new Date(1.6e12 + int(1e9)),
      () => ({formula: `A${1 + int(9)}+1`, result: int(9)}),
      () => ({text: 'link', hyperlink: 'http://example.com'}),
      () => ({richText: [{text: 'a'}, {font: {bold: true}, text: 'b'}]}),
      () => ({error: '#N/A'}),
      () => ({some: 'json'}),
    ][int(13)]();
  const values = () => Array.from({length: 1 + int(6)}, value);
  const row = () => 1 + int(8);
  const col = () => 1 + int(6);
  const kinds = [
    () => ['addRow', values()],
    () => ['addRow', values()],
    () => ['addRow', {k1: value(), k3: value()}],
    () => ['insertRow', row(), values(), ['n', 'i', 'i+', 'o', 'o+'][int(5)]],
    () => ['spliceRows', row(), int(3), values()],
    () => ['spliceRows', row(), int(3)],
    () => ['spliceColumns', col(), int(3), values()],
    () => ['spliceColumns', col(), int(2)],
    () => ['splice', row(), col(), int(3), value()],
    () => ['duplicateRow', row(), 1 + int(2), r() > 0.5],
    () => ['cell', row(), col(), value()],
    () => ['cell', row(), col(), value()],
    () => ['cellFont', row(), col(), FONTS[int(3)]],
    () => ['cellStyleFont', row(), col(), FONTS[int(3)]],
    () => ['copyStyle', row(), col(), row(), col()],
    () => ['rowFont', row(), FONTS[int(3)]],
    () => ['rowStyle', row(), {fill: FILL}],
    () => ['columnFormat', col(), ['0.00', undefined, 'dd/mm/yyyy'][int(3)]],
    () => ['columnStyle', col(), {border: BORDER}],
    () => ['merge', row(), col(), int(2), int(3)],
    () => ['mergeWithoutStyle', row(), col(), int(2), int(3)],
    () => ['unmerge', row(), col()],
    () => ['note', row(), col()],
    () => ['touch', row()],
    () => ['copyModel'],
  ];
  return Array.from({length: n}, () => kinds[int(kinds.length)]());
};

const apply = (lib, list) => {
  const workbook = new lib.Workbook();
  let ws = workbook.addWorksheet('test');
  ws.columns = [{key: 'k1', header: 'One'}, {key: 'k2', style: {numFmt: '0%'}}, {key: 'k3'}];
  const run = {
    addRow: v => ws.addRow(v),
    insertRow: (n, v, s) => ws.insertRow(n, v, s),
    spliceRows: (...args) => ws.spliceRows(...args),
    spliceColumns: (...args) => ws.spliceColumns(...args),
    splice: (n, ...args) => ws.getRow(n).splice(...args),
    duplicateRow: (n, count, insert) => ws.duplicateRow(n, count, insert),
    cell: (n, c, v) => {
      ws.getCell(n, c).value = v;
    },
    cellFont: (n, c, v) => {
      ws.getCell(n, c).font = v;
    },
    cellStyleFont: (n, c, v) => {
      ws.getRow(n).getCell(c).style.font = v;
    },
    copyStyle: (n, c, n2, c2) => {
      ws.getCell(n, c).style = ws.getCell(n2, c2).style;
    },
    rowFont: (n, v) => {
      ws.getRow(n).font = v;
    },
    rowStyle: (n, v) => {
      ws.getRow(n).style = v;
    },
    columnFormat: (c, v) => {
      ws.getColumn(c).numFmt = v;
    },
    columnStyle: (c, v) => {
      ws.getColumn(c).style = v;
    },
    merge: (n, c, h, w) => ws.mergeCells(n, c, n + h, c + w),
    mergeWithoutStyle: (n, c, h, w) => ws.mergeCellsWithoutStyle(n, c, n + h, c + w),
    unmerge: (n, c) => ws.unMergeCells(n, c, n, c),
    note: (n, c) => {
      ws.getCell(n, c).note = `note ${n}`;
    },
    touch: n => ws.getRow(n).eachCell({includeEmpty: true}, cell => [cell.text, cell.style]),
    copyModel: () => {
      const copy = workbook.addWorksheet(`copy ${workbook.worksheets.length}`);
      const name = copy.name;
      copy.model = Object.assign(ws.model, {mergeCells: ws.model.merges});
      copy.name = name;
      ws = copy;
    },
  };
  return list.map(([name, ...args]) => {
    let error;
    try {
      run[name](...args);
    } catch (e) {
      error = e.message;
    }
    return {name, args, error, sheet: snapshot(ws)};
  });
};

describe('compact rows', () => {
  it('give the same sheet as the original after random operations', function() {
    this.timeout(60000);
    for (let seed = 1; seed <= 150; seed++) {
      const list = operations(seed, 25);
      const expected = apply(Original, list);
      const actual = apply(ExcelJS, operations(seed, 25));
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

  it('share the style of merged cells', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    ws.addRow(['title']);
    ws.mergeCells('A1:C1');
    ws.getCell('A1').border = {top: {style: 'thin'}};
    expect(ws.getCell('C1').border).to.deep.equal({top: {style: 'thin'}});
  });

  it('do not make cells for plain values', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('a');
    const row = ws.addRow([1, 'a', true, new Date(), null]);
    row.font = {bold: true};
    expect(row.values.length).to.equal(5);
    expect(row._slots.some(slot => slot instanceof Object && !(slot instanceof Date))).to.equal(false);
  });
});
