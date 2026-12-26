// Random edits of a sheet, the same for the original ExcelJS and for this library.
const {known} = require('./known-changes');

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
    }, known)
  );
};

const random = seed => () => {
  seed = (seed * 1103515245 + 12345) % 2147483648;
  return seed / 2147483648;
};

const FONTS = [{bold: true}, {italic: true, size: 9}, {name: 'Arial'}];
const FILL = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFF0000'}};
const BORDER = {top: {style: 'thin'}};

const MOVES = ['insertRow', 'spliceRows', 'spliceColumns', 'splice', 'duplicateRow'];
// what it does right: at least as many new rows or cells as old ones
const isRight = ([name, ...args]) => {
  if (name === 'spliceColumns') return false;
  if (name === 'spliceRows') return args[1] <= args.length - 2;
  if (name === 'splice') return args[2] <= args.length - 3;
  return true;
};
const STAYS = ['merge', 'mergeWithoutStyle', 'unmerge', 'note'];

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
      () => ({formula: `A${1 + int(9)}+1`, result: int(9) || 1}),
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
  const list = Array.from({length: n}, () => kinds[int(kinds.length)]());
  // ExcelJS leaves merged cells and notes behind when rows move, see splice.spec.js. So a list has
  // the ones or the others, and what goes away for good is only there
  const left = seed % 2 ? MOVES : STAYS;
  return list.filter(step => !left.includes(step[0]) && isRight(step));
};

// does the operations and gives the errors, or everything if `look`
const edit = (workbook, ws, list, look) => {
  const run = {
    addRow: v => ws.addRow(v),
    insertRow: (n, v, s) => ws.insertRow(n, v, s),
    spliceRows: (...args) => ws.spliceRows(...args),
    spliceColumns: (...args) => ws.spliceColumns(...args),
    splice: (n, ...args) => ws.getRow(n).splice(...args),
    // of a row that is not there it is an error in ExcelJS, see splice.spec.js
    duplicateRow: (n, count, insert) => ws.findRow(n) && ws.duplicateRow(n, count, insert),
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
    touch: n => ws.getRow(n).eachCell({includeEmpty: true}, cell => [cell.master === cell && cell.text, cell.style]),
    copyModel: () => {
      const copy = workbook.addWorksheet(`copy ${workbook.worksheets.length}`);
      const {name} = copy;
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
    return look ? {name, args, error, sheet: snapshot(ws)} : error;
  });
};

// `look` reads the whole sheet after each step
const apply = (lib, list, look) => {
  const workbook = new lib.Workbook();
  workbook.created = workbook.modified = new Date(1.6e12);
  const ws = workbook.addWorksheet('test');
  ws.columns = [{key: 'k1', header: 'One'}, {key: 'k2', style: {numFmt: '0%'}}, {key: 'k3'}];
  return {steps: edit(workbook, ws, list, look), workbook};
};

module.exports = {random, operations, apply, edit, snapshot};
