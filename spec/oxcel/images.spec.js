// Pictures of a sheet: which one is where, how big it is, and what of it is there after load and write.
const JSZip = require('jszip');
const {check, relsNameOf, PNG} = require('./package');

const ExcelJS = verquire('exceljs');

const PNG2 = Buffer.concat([PNG, Buffer.from('2')]);
const PNG3 = Buffer.concat([PNG, Buffer.from('3')]);

const load = async buffer => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  return wb;
};

const create = (options = {}) => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('a', options);
  return {wb, ws, add: buffer => wb.addImage({buffer, extension: 'png'})};
};

const write = async wb => check(await wb.xlsx.writeBuffer());

// the parts of a file after `changes`: {name: text => text, or a new content, or null to remove it}
const patch = async (buffer, changes) => {
  const zip = await JSZip.loadAsync(buffer);
  for (const [name, change] of Object.entries(changes)) {
    if (change === null) zip.remove(name);
    else zip.file(name, typeof change === 'function' ? change(await zip.file(name).async('string')) : change);
  }
  return zip.generateAsync({type: 'nodebuffer'});
};

const DRAWING1 = 'xl/drawings/drawing1.xml';

// the bytes that each picture of a drawing shows
const shown = ({text, rels, parts}, name = DRAWING1) =>
  [...text(name).matchAll(/r:embed="(\w+)"/g)].map(([, id]) => parts[rels[name][id].part]);

describe('the picture of each place', () => {
  it('is the one of addImage when a picture is there twice', async () => {
    const {wb, ws, add} = create();
    const [one, two] = [add(PNG), add(PNG2)];
    [two, one, one, two].forEach((id, i) => ws.addImage(id, `A${i + 1}:A${i + 1}`));
    // the first of another sheet is the last of this one
    const other = wb.addWorksheet('b');
    [two, add(PNG3), two].forEach((id, i) => {
      other.addImage(id, {tl: {col: i, row: 0}, ext: {width: 9, height: 9}, hyperlinks: {hyperlink: 'https://example.com'}});
    });
    const file = await write(wb);
    expect(shown(file)).to.deep.equal([PNG2, PNG, PNG, PNG2]);
    expect(shown(file, 'xl/drawings/drawing2.xml')).to.deep.equal([PNG2, PNG3, PNG2]);
    // one rel for each picture is enough
    expect(file.text(relsNameOf(DRAWING1)).match(/<Relationship /g)).to.have.length(2);
  });
});
