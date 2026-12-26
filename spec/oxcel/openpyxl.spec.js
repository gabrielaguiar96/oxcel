// Files as OpenPyXL writes them: absolute targets, and other names for the parts of the notes.
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const RELS = 'xl/worksheets/_rels/sheet1.xml.rels';

const file = async (change = () => {}) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S');
  sheet.addTable({name: 'Sales', ref: 'A1', columns: [{name: 'a'}, {name: 'b'}], rows: [[1, 2]]});
  sheet.getCell('A2').note = {texts: [{text: 'look'}, {font: {bold: true}, text: ' here'}], margins: {insetmode: 'custom', inset: [0.1, 0.2, 0.3, 0.4]}};
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const move = async (from, to) => {
    zip.file(to, await zip.file(from).async('nodebuffer'));
    zip.remove(from);
  };
  await move('xl/comments1.xml', 'xl/comments/comment1.xml');
  await move('xl/drawings/vmlDrawing1.vml', 'xl/drawings/commentsDrawing1.vml');
  const rels = (await zip.file(RELS).async('string'))
    .replace('../comments1.xml', '/xl/comments/comment1.xml')
    .replace('../drawings/vmlDrawing1.vml', '/xl/drawings/commentsDrawing1.vml')
    .replace('../tables/table1.xml', '/xl/tables/table1.xml');
  const types = (await zip.file('[Content_Types].xml').async('string')).replace('/xl/comments1.xml', '/xl/comments/comment1.xml');
  zip.file(RELS, rels);
  zip.file('[Content_Types].xml', types);
  await change(zip);
  return zip.generateAsync({type: 'nodebuffer'});
};
const load = async buffer => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  return workbook;
};
const check = workbook => {
  const [sheet] = workbook.worksheets;
  expect(sheet.getTable('Sales').rows).to.deep.equal([[1, 2]]);
  expect(sheet.getCell('A2').note.texts[0].text).to.equal('look');
  expect(sheet.getCell('A2').note.margins.inset).to.deep.equal([0.1, 0.2, 0.3, 0.4]);
};

describe('files of OpenPyXL', () => {
  it('have their tables and notes', async () => {
    const workbook = await load(await file());
    check(workbook);
    const buffer = await workbook.xlsx.writeBuffer();
    check(await load(buffer));
    const names = Object.keys((await JSZip.loadAsync(buffer)).files);
    expect(names.filter(name => /(omment|vml|table).*[.]/.test(name)).sort()).to.deep.equal([
      'xl/comments1.xml',
      'xl/drawings/vmlDrawing1.vml',
      'xl/tables/table1.xml',
    ]);
  });

  it('can have the drawing of the notes first', async () => {
    check(
      await load(
        await file(async zip => {
          const xml = await zip.file(RELS).async('string');
          const [start, ...rels] = xml.split(/(?=<Relationship )/);
          rels[rels.length - 1] = rels[rels.length - 1].replace('</Relationships>', '');
          zip.file(RELS, `${start}${rels.reverse().join('')}</Relationships>`);
        })
      )
    );
  });

  it('can lack a part, or a rel', async () => {
    const parts = ['xl/comments/comment1.xml', 'xl/drawings/commentsDrawing1.vml', 'xl/tables/table1.xml'];
    const workbook = await load(await file(zip => parts.forEach(name => zip.remove(name))));
    expect(workbook.worksheets[0].getTables()).to.deep.equal([]);
    expect(workbook.worksheets[0].getCell('B2').value).to.equal(2);
    await workbook.xlsx.writeBuffer();
    const other = await load(
      await file(async zip => {
        const xml = await zip.file(RELS).async('string');
        zip.file(RELS, xml.replace(/<Relationship [^>]*table1.xml"[^>]*>/, ''));
      })
    );
    expect(other.worksheets[0].getTables()).to.deep.equal([]);
  });
});
