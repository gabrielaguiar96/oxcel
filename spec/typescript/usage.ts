// What people write with the types. Nothing runs it: types.spec.js only compiles it, and it must
// have no error. It needs the types of Node
import * as fs from 'fs';
import {
  Buffer as ExcelBuffer,
  Chart,
  ChartOptions,
  Chartsheet,
  FileChart,
  Color,
  Column,
  Image,
  ImagePosition,
  IsolatedReadError,
  PaperSize,
  PlainValue,
  Range,
  Row,
  TableProperties,
  TableStyleProperties,
  Workbook,
  Worksheet,
  stream,
  listSheets,
  readRows,
} from '../../index';
import * as Index from '../../index';

const workbook = new Workbook();
const worksheet: Worksheet = workbook.addWorksheet('one');

// what the functions that take a file accept
export async function load(node: Buffer, bytes: Uint8Array, array: ArrayBuffer) {
  await workbook.xlsx.load(node);
  await workbook.xlsx.load(bytes);
  await workbook.xlsx.load(array);
  await workbook.xlsx.load(fs.readFileSync('a.xlsx'));

  const written = await workbook.xlsx.writeBuffer();
  await workbook.xlsx.load(written);

  // code of today that must go on
  const own: ExcelBuffer = written;
  const plain: ArrayBuffer = written;
  const copy: Buffer = Buffer.from(written);

  // it is a Buffer of Node
  const view: Uint8Array = written;
  const csv: Buffer = await workbook.csv.writeBuffer();
  const all: Buffer = Buffer.concat([written, csv]);
  fs.writeFileSync('b.xlsx', written);
  const text: string = written.toString('base64') + written[0] + written.readUInt32LE(0);
  return [own, plain, copy, written.byteLength, view, all, text];
}

export function images(node: Buffer, bytes: Uint8Array, array: ArrayBuffer) {
  const id: number = workbook.addImage({buffer: node, extension: 'png'});
  workbook.addImage({buffer: bytes, extension: 'jpeg'});
  workbook.addImage({buffer: array, extension: 'gif'});
  workbook.addImage({base64: 'AAAA', extension: 'png'});
  workbook.addImage({filename: 'a.png', extension: 'png'});
  workbook.addImage(workbook.getImage(id));

  worksheet.addImage(id, 'A1:B2');
  worksheet.addImage(id, {tl: {col: 0, row: 31}, br: {col: 15, row: 31}});
  worksheet.addImage(id, {tl: {col: 0.5, row: 1.5}, br: {col: 2, row: 3}, editAs: 'oneCell'});
  worksheet.addImage(id, {tl: {nativeCol: 1, nativeRow: 2}, br: {nativeCol: 3, nativeRow: 4, nativeRowOff: 9525}});
  worksheet.addImage(id, {tl: {col: 1, row: 1}, ext: {width: 10, height: 20}, hyperlinks: {hyperlink: 'https://example.com'}});
  worksheet.getImages().forEach(image => {
    worksheet.addImage(Number(image.imageId), image.range);
    const {nativeCol, nativeRow} = image.range.tl;
    return nativeCol + nativeRow;
  });
}

export function sheet(range: Range) {
  worksheet.pageSetup.paperSize = PaperSize.A3;
  worksheet.pageSetup.paperSize = PaperSize.A4;

  worksheet.dataValidations.add('D2:D9999', {type: 'list', formulae: ['"a,b"']});
  const rule = worksheet.dataValidations.find('D2');
  const type: string | undefined = rule && rule.type;
  worksheet.dataValidations.remove('D2:D9999');

  range.forEachAddress((address, row, col) => {
    worksheet.getCell(address).value = row + col;
  });

  const {dimensions} = worksheet.addRow([1, 2, 3]);
  const columns: number = dimensions ? dimensions.max - dimensions.min : 0;

  worksheet.addTable({
    name: 'Table',
    ref: 'A1',
    style: {theme: null, showRowStripes: true},
    columns: [{name: 'one'}],
    rows: [[1]],
  });

  const color: Partial<Color> = {argb: 'FFFF0000'};
  worksheet.addConditionalFormatting({
    ref: 'A1:A9',
    rules: [
      {
        type: 'dataBar',
        priority: 1,
        cfvo: [{type: 'min'}, {type: 'max'}],
        color,
        borderColor: color,
        negativeFillColor: color,
        negativeBorderColor: color,
        axisColor: color,
      },
    ],
  });

  const cell = worksheet.getCell('A1');
  cell.note = {texts: [{text: 'note'}], author: 'me', size: {width: 200, height: 100}};
  // the number of the column is a number, and ExcelJS has `string` in its types
  const next: number = cell.col + cell.fullAddress.col;
  return [type, columns, parseInt(cell.col, 10), Number(cell.row), next, cell.row === 1];
}

export async function streams() {
  const writer = new stream.xlsx.WorkbookWriter({stream: fs.createWriteStream('a.xlsx'), date1904: true});
  writer.stream.on('error', () => undefined);
  writer.addWorksheet('one').addRow([1]).commit();
  // with this type, what does not work in a stream is an error
  const sheet: stream.xlsx.WorksheetWriter = writer.addWorksheet('two');
  sheet.columns = [{key: 'a', width: 9}];
  sheet.addRows([[1], {a: 2}]);
  sheet.eachRow((row, number) => row.number === number);
  sheet.addChart({type: 'pie', data: 'A1:B3'}, 'D2');
  // @ts-expect-error
  sheet.insertRow(1, []);
  // @ts-expect-error
  sheet.addTable({name: 'Table', ref: 'A1', columns: [], rows: []});
  sheet.commit();
  await writer.commit();
  await workbook.xlsx.write(fs.createWriteStream('b.xlsx'));
  await workbook.xlsx.read(fs.createReadStream('b.xlsx'));
  workbook.csv.createInputStream().on('done', () => undefined);

  for await (const reader of new stream.xlsx.WorkbookReader('a.xlsx', {})) {
    const name: string = reader.name;
    const column: Column = reader.getColumn(1);
    for await (const row of reader) {
      const typed: Row = row;
      typed.getCell(name).value = column.number;
    }
  }
}

export const same: Index.Workbook = workbook;

// what people read must not get wider
export function read(position: ImagePosition, image: Image, style: TableStyleProperties, table: TableProperties) {
  const col: number = position.tl.col;
  const buffer: ExcelBuffer | undefined = image.buffer;
  const theme: string | undefined = style.theme;
  worksheet.addImage(1, position);
  const added: string | undefined = worksheet.addTable(table).style.theme;
  const stored: ExcelBuffer | undefined = workbook.getImage(1).buffer;
  return [col, buffer, theme, added, stored];
}

export function charts(): Array<Chart | FileChart> {
  worksheet.addChart({type: 'column', data: 'A1:C13'}, 'F2:M18');
  worksheet.addChart(
    {
      type: 'column',
      title: {richText: [{text: 'Sales', font: {bold: true, color: '#C00000'}}]},
      legend: {position: 'topRight', font: {size: 9}},
      series: [
        {name: {formula: 'B1'}, categories: 'A2:A13', values: 'B2:B13', color: {theme: 4, tint: 0.4}},
        {
          name: 'Margin',
          values: 'D2:D13',
          type: 'line',
          axis: 'secondary',
          line: {width: 3, dash: 'longDash'},
          marker: {symbol: 'diamond', size: 8},
          labels: {position: 'above', numFmt: '0%'},
          points: [{index: 0, color: '#00B050'}],
        },
      ],
      xAxis: {min: new Date(0), majorUnit: 1, majorTimeUnit: 'months', title: {formula: 'A1'}},
      yAxis: {gridlines: false, minorGridlines: {color: '#112233'}, crosses: 'max'},
      y2Axis: {title: false, logBase: 10},
    },
    {tl: {col: 5, row: 19}, br: {col: 13, row: 36}, editAs: 'twoCell'}
  );
  const options: ChartOptions = {type: 'pie', data: 'Sales', labels: {percent: true}, legend: 'right'};
  // the font and the color of a cell are good for a chart
  options.font = worksheet.getCell('A1').font;
  const {name = 'Calibri'} = worksheet.getCell('A1').effectiveFont;
  worksheet.getCell('A1').font = {...worksheet.getCell('A1').effectiveFont, name, bold: true};
  const chart: Chart = worksheet.addChart(options, {tl: {col: 1, row: 1}, ext: {width: 480, height: 288}});
  chart.options = {...chart.options, title: 'New'};
  const row: number = chart.range.tl.row;
  new stream.xlsx.WorkbookWriter({}).addWorksheet('one').addChart(options, {tl: {col: 1, row}});
  worksheet.removeChart(chart);
  worksheet.addChart(
    {
      type: 'bubble',
      bubbleScale: 40,
      series: [
        {
          categories: 'A2:A9',
          values: 'B2:B9',
          sizes: 'C2:C9',
          labels: {size: true},
          trendline: {type: 'polynomial', order: 3, line: {dash: 'dash'}},
          errorBars: {type: 'custom', plus: 'D2:D9', direction: 'plus'},
          xErrorBars: {type: 'fixed', value: 1, endCap: false},
        },
      ],
    },
    'E2'
  );
  const panel: Chartsheet = workbook.addChartsheet('Panel', {type: 'radar', radarStyle: 'filled', data: 'Data!A1:C9'}, {state: 'hidden'});
  panel.chart.options = {...panel.chart.options, title: 'New'};
  workbook.chartsheets.forEach(sheet => workbook.removeChartsheet(sheet));
  worksheet.getCharts().forEach(own => {
    if (own.isFromFile === true) {
      const cells: string | undefined = own.series[0].values;
      return [own.type === 'waterfall', own.type === 'column', own.title, own.range && own.range.tl.col, cells];
    }
    worksheet.removeChart(own);
    return own.options.series;
  });
  return worksheet.getCharts();
}

export async function whatIsLeft(file: ArrayBuffer): Promise<string[]> {
  const workbook = new Workbook();
  await workbook.xlsx.load(file, {allowIncomplete: true});
  const lost = workbook.warnings.filter(({feature}) => feature === 'incomplete');
  return lost.map(({worksheet = '', part = '', lastCell = '', cells = [], count}) => [worksheet, part, lastCell, count, ...cells].join());
}

export async function strangers(file: Uint8Array): Promise<PlainValue[]> {
  const {sheets, hasMacros} = await listSheets(file, {timeoutMs: 5000});
  if (hasMacros || sheets[0].state !== 'visible') return [];
  const found: PlainValue[] = [];
  try {
    for await (const {sheet, rows} of readRows(file, {values: 'plain', sheets: [sheets[0].name, 2], maxRows: 100, allowIncomplete: true})) {
      for (const {number, values} of rows) found.push(sheet.name, number, values[1]);
    }
    for await (const {rows, csv} of readRows('a.csv', {format: 'csv', csv: {parserOptions: {encoding: 'utf16le'}}})) {
      rows[0].values[1] = {formula: 'A1'};
      if (csv && csv.delimiter === ';') found.push(csv.encoding, sheets.filter(({type}) => type === 'worksheet').length);
    }
  } catch (error) {
    if (!(error instanceof IsolatedReadError) || error.code !== 'OXCEL_LIMIT') throw error;
  }
  return found;
}
