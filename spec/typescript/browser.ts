// A project for the browser, without the types of Node. types.spec.js only compiles it
import {Workbook} from '../../index';

export async function download(file: File) {
  const workbook = new Workbook();
  await workbook.xlsx.load(await file.arrayBuffer());
  const image = workbook.addImage({buffer: new Uint8Array(8), extension: 'png'});
  workbook.worksheets[0].addImage(image, {tl: {col: 1, row: 1}, ext: {width: 10, height: 10}});
  return new Blob([await workbook.xlsx.writeBuffer()]);
}
