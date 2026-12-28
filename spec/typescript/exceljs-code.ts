// Code that compiles with the types of ExcelJS 4.4.0, right or wrong when it runs. It must go on to
// compile. types.spec.js only compiles it
import * as fs from 'fs';
import * as ExcelJS from '../../index';
import {Cell, Row, Worksheet, Workbook, Address} from '../../index';

const workbook = new ExcelJS.Workbook();
const worksheet = workbook.addWorksheet('a');
const cell = worksheet.getCell('A1');

export async function buffers(res: {send(x: any): void; end(x: Buffer): void}) {
  const written = await workbook.xlsx.writeBuffer();
  const own: ExcelJS.Buffer = written;
  const plain: ArrayBuffer = written;
  const cast = written as Buffer;
  const cast2 = written as unknown as Buffer;
  const cast3 = (await workbook.xlsx.writeBuffer()) as Buffer;
  const cast4 = written as any as Uint8Array;
  const copy = Buffer.from(written);
  const copy2 = Buffer.from(written as ArrayBuffer);
  const bytes = new Uint8Array(written);
  const part: ArrayBuffer = written.slice(0, 10);
  const size: number = written.byteLength;
  res.send(written);
  res.end(Buffer.from(written));
  fs.writeFileSync('x', Buffer.from(written));
  fs.writeFileSync('x', new Uint8Array(written));
  await workbook.xlsx.load(written);
  await workbook.xlsx.load(await workbook.xlsx.writeBuffer() as ArrayBuffer);
  const csv: ExcelJS.Buffer = await workbook.csv.writeBuffer();
  workbook.addImage({buffer: written, extension: 'png'});
  return [own, plain, cast, cast2, cast3, cast4, copy, copy2, bytes, part, size, csv];
}
export const make = async (): Promise<ExcelJS.Buffer> => workbook.xlsx.writeBuffer();
export const make2 = async (): Promise<ArrayBuffer> => workbook.xlsx.writeBuffer();
export const make3 = (): PromiseLike<ArrayBuffer> => workbook.xlsx.writeBuffer().then(x => x);
export let kept: ExcelJS.Buffer | undefined;
workbook.xlsx.writeBuffer().then(data => { kept = data; });
export interface Holder { file: ExcelJS.Buffer }
export const holder = async (): Promise<Holder> => ({file: await workbook.xlsx.writeBuffer()});

export function positions(address: Address) {
  const c: string = cell.col;
  const r: string = cell.row;
  const n = parseInt(cell.col, 10) + parseInt(cell.row);
  const m = Number(cell.col) + +cell.row;
  const u = cell.col as unknown as number;
  const v = cell.col as any as number;
  worksheet.getColumn(cell.col).width = 5;
  worksheet.getRow(Number(cell.row));
  const key = `${cell.col}:${cell.row}`;
  const map: Record<string, number> = {};
  map[cell.col] = 1;
  const {col, row, address: a} = cell;
  const set = new Set<string>(); set.add(cell.col);
  const own: Address = {address: 'A1', col: '1', row: '1', $col$row: '$A$1'};
  const same = cell.col === '1';
  const cols = [cell.col, cell.row].map(x => x.length);
  return [c, r, n, m, u, v, key, col, row, a, own, same, address.col, cols];
}

const setWidths = (sheet: Worksheet) => sheet.columns.forEach(c => { c.width = 1; });
const setProps = (book: Workbook) => { book.creator = 'x'; };
export async function streams() {
  const writer = new ExcelJS.stream.xlsx.WorkbookWriter({filename: 'x', useStyles: true});
  const sheet: Worksheet = writer.addWorksheet('a', {views: [{state: 'frozen', ySplit: 1}]});
  const sheet2 = writer.addWorksheet('b');
  setWidths(sheet2); setWidths(sheet); setProps(writer);
  const wide: Workbook = writer;
  sheet2.columns = [{header: 'a', key: 'a', width: 3}];
  sheet2.addRow({a: 1}).commit();
  sheet2.addRows([[1]]);
  sheet2.getCell('A1').value = 1;
  sheet2.mergeCells('A1:B1');
  sheet2.commit();
  sheet2.insertRow(1, [1]);
  let current = writer.getWorksheet('a');
  current = sheet2; current = worksheet;
  let later = writer.addWorksheet('c');
  later = worksheet;
  const list: Worksheet[] = [sheet2, worksheet];
  writer.worksheets.forEach(s => s.name);
  writer.eachSheet((s, id) => `${s.name}${id}`);
  writer.title = 'x'; writer.properties.date1904 = true;
  await writer.commit();
  return [wide, current, later, list];
}
class MyWriter extends ExcelJS.stream.xlsx.WorkbookWriter {
  constructor() { super({filename: 'x'}); }
  addWorksheet(name?: string): Worksheet { return super.addWorksheet(name); }
}
export const mine = new MyWriter();
export const each = (row: Row) => row.eachCell((c: Cell, i: number) => c.col === String(i));

// the types without `export` in ExcelJS can be used too
export type Hidden = [ExcelJS.HeaderArray, ExcelJS.HeaderTransformFunction, ExcelJS.QuoteColumnMap, ExcelJS.QuoteColumns, ExcelJS.RowMap];
export type Hidden2 = [ExcelJS.RowHashArray, ExcelJS.RowArray, ExcelJS.Rows, ExcelJS.RowTransformCallback, ExcelJS.RowTransformFunction];
