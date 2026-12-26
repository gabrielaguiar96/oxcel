// What an .xls has besides its cells and drawings: about the file, its printer, its styles and its texts.
const JSZip = require('jszip');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const partsOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const parts = {};
  for (const name of Object.keys(zip.files)) {
    if (/\.(xml|rels|vml)$/.test(name)) parts[name] = await zip.file(name).async('string');
  }
  return parts;
};
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
const GLOBALS = [X.font('Arial'), X.xf()];
const CELL = X.number(0, 0, 1);

(engine && engine.name === 'rust' ? describe : describe.skip)('what an .xls has about its file', () => {
  it('a workbook in a document of another program shows the same cells', async () => {
    const book = range => load(X.file([CELL], {globals: [...GLOBALS, record(0xde, u16(0x0fe0), range)]}));
    const workbook = await book(cat(u16(1, 48), u8(0, 16)));
    expect(workbook.warnings).to.deep.equal([]);
    expect((await partsOf(workbook))['xl/workbook.xml']).to.include('<oleSize ref="A2:Q49"/>');
    // the wrong way around, and cut
    for (const range of [cat(u16(48, 1), u8(0, 16)), u16(1)]) {
      expect((await partsOf(await book(range)))['xl/workbook.xml']).not.to.include('oleSize');
    }
  });

  it('a shared workbook, a template and a web page have a warning', async () => {
    const globals = [...GLOBALS, record(0x60), record(0x80b, u16(0x80b), Buffer.alloc(10))];
    const Workbook = X.stream({globals, sheets: [{name: 'Sheet1', records: [CELL]}]});
    const workbook = await load(X.container({Workbook, 'Revision Log': u32(0), 'User Names': u32(0)}));
    expect(warningsOf(workbook)).to.deep.equal([['template', 1], ['webOptions', 1], ['sharedWorkbook', 1]]);
    expect(workbook.worksheets[0].getCell('A1').value).to.equal(1);
    workbook.warnings.forEach(({message}) => expect(message).to.be.a('string'));
  });
});
