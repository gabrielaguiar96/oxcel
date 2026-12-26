// What people write with the types. Nothing runs it: types.spec.js only compiles it, and it must
// have no error. It needs the types of Node
import * as fs from 'fs';
import {
  Buffer as ExcelBuffer,
  Color,
  Column,
  Image,
  ImagePosition,
  PaperSize,
  Range,
  Row,
  TableProperties,
  TableStyleProperties,
  Workbook,
  Worksheet,
  stream,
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
  return [own, plain, copy, written.byteLength];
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
  return [type, columns, parseInt(cell.col, 10), Number(cell.row)];
}

export async function streams() {
  const writer = new stream.xlsx.WorkbookWriter({stream: fs.createWriteStream('a.xlsx')});
  writer.stream.on('error', () => undefined);
  writer.addWorksheet('one').addRow([1]).commit();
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
