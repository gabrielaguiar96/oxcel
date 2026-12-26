// Macros are kept as bytes, and only in a file whose name and type say that it has macros: Excel does not
// open a .xlsx with a macro, nor a .xlsm that says that it is a .xlsx.
const fs = require('fs');
const os = require('os');
const path = require('path');
const {PassThrough} = require('stream');
const x = require('./package');

const ExcelJS = verquire('exceljs');

const {anchor, build, check, drawing, picture, rels, shape, types, PNG} = x;

const VBA = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 1, 2, 255, 254, 13, 10]);
const SIGNATURE = Buffer.from([1, 2, 3, 0, 255]);

const withMacros = (options = {}) =>
  build({
    type: types.xlsm,
    codeName: 'EstaPastaDeTrabalho',
    sheets: [{name: 'Data', codeName: 'Plan1'}, {name: 'Report', codeName: 'Plan2', drawing: '../drawings/drawing1.xml'}],
    workbookRels: {rId9: ['vba', 'vbaProject.bin']},
    ...options,
    parts: {
      'xl/vbaProject.bin': [VBA, types.vba],
      'xl/_rels/vbaProject.bin.rels': rels({rId1: ['vbaSignature', 'vbaProjectSignature.bin']}),
      'xl/vbaProjectSignature.bin': [SIGNATURE, types.vbaSignature],
      'xl/drawings/drawing1.xml': [
        drawing(
          anchor([3, 1], shape(2, 'Button', 'Run', {macro: '[0]!Run'})) +
            anchor([3, 15], picture(3, 'rId1', ' macro="[0]!Print"'))
        ),
        types.drawing,
      ],
      'xl/drawings/_rels/drawing1.xml.rels': rels({rId1: ['image', '../media/image1.png']}),
      'xl/media/image1.png': PNG,
      ...options.parts,
    },
  });

const load = async buffer => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  return wb;
};

const codeNames = file =>
  ['xl/workbook.xml', ...file.names.filter(name => /^xl\/worksheets\/[^/]*$/.test(name))].map(
    name => (/<(?:workbookPr|sheetPr)[^>]* codeName="([^"]*)"/.exec(file.text(name)) || [])[1]
  );

const expectMacros = file => {
  expect(file.mainType).to.equal(types.xlsm);
  const [name] = file.follow('xl/workbook.xml', 'vba');
  expect(file.parts[name].equals(VBA)).to.equal(true);
  expect(file.typeOf(name)).to.equal(types.vba);
  const [signature] = file.follow(name, 'vbaSignature');
  expect(file.parts[signature].equals(SIGNATURE)).to.equal(true);
  expect(file.typeOf(signature)).to.equal(types.vbaSignature);
};

const expectNoMacros = file => {
  expect(file.mainType).to.equal(types.xlsx);
  expect(file.names.join()).not.to.match(/vba/i);
  expect(file.text('xl/workbook.xml')).not.to.include('codeName');
};

describe('macros', function() {
  this.timeout(20000);
  let folder;
  before(() => {
    folder = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-macros-'));
  });
  after(() => {
    fs.rmSync(folder, {recursive: true});
  });
  const inFile = async (wb, name, options) => {
    const file = path.join(folder, name);
    await wb.xlsx.writeFile(file, options);
    return check(fs.readFileSync(file));
  };

  it('stay in a .xlsm, with the names that they use', async () => {
    const wb = await load(await withMacros());
    wb.getWorksheet('Data').getCell('A9').value = 'edited';
    wb.getWorksheet('Data').name = 'New name';
    for (const name of ['a.xlsm', 'b.XLSM']) {
      const file = await inFile(wb, name);
      expectMacros(file);
      expect(codeNames(file)).to.deep.equal(['EstaPastaDeTrabalho', 'Plan1', 'Plan2']);
      expect(file.text(file.drawingOf('Report'))).to.match(/<xdr:sp macro="\[0\]!Run"[^]*<xdr:pic macro="\[0\]!Print"/);
    }
  });

  it('stay when a .xlsm is read and written many times', async () => {
    let wb = await load(await withMacros());
    for (let i = 0; i < 3; i++) {
      const name = path.join(folder, `again${i}.xlsm`);
      await wb.xlsx.writeFile(name);
      wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(name);
    }
    expectMacros(await inFile(wb, 'last.xlsm'));
  });

  it('go away in a .xlsx, that Excel can open', async () => {
    const wb = await load(await withMacros());
    const file = await inFile(wb, 'a.xlsx');
    expectNoMacros(file);
    // the shapes are still there, as when Excel saves without macros
    expect(file.text(file.drawingOf('Report'))).to.include('<xdr:sp ');
    // and nothing is lost in the workbook
    expectMacros(await inFile(wb, 'after.xlsm'));
  });

  it('go to a buffer or a stream only when somebody asks', async () => {
    const wb = await load(await withMacros());
    expectNoMacros(await check(await wb.xlsx.writeBuffer()));
    expectNoMacros(await check(await wb.xlsx.writeBuffer({macros: false})));
    expectMacros(await check(await wb.xlsx.writeBuffer({macros: true})));
    const chunks = [];
    const stream = new PassThrough();
    stream.on('data', chunk => chunks.push(chunk));
    await wb.xlsx.write(stream, {macros: true});
    expectMacros(await check(Buffer.concat(chunks)));
  });

  it('are refused in a .xlsx, before the file changes', async () => {
    const wb = await load(await withMacros());
    const name = path.join(folder, 'old.xlsx');
    fs.writeFileSync(name, 'old');
    const error = await wb.xlsx.writeFile(name, {macros: true}).then(() => null, e => e);
    expect(error && error.message).to.include('.xlsm');
    expect(fs.readFileSync(name, 'utf8')).to.equal('old');
  });

  it('go away in a .xlsm when somebody asks', async () => {
    const file = await inFile(await load(await withMacros()), 'b.xlsm', {macros: false});
    expect(file.mainType).to.equal(types.xlsm);
    expect(file.names.join()).not.to.match(/vba/i);
  });

  it('are not needed for a .xlsm, but its type is', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('a').getCell('A1').value = 1;
    expect((await inFile(wb, 'c.xlsm')).mainType).to.equal(types.xlsm);
    expect((await inFile(wb, 'c.xltm')).mainType).to.include('template.macroEnabled');
    expect((await inFile(wb, 'c.xlsx')).mainType).to.equal(types.xlsx);
  });

  it('see each name once when a sheet is copied, added or removed', async () => {
    const wb = await load(await withMacros());
    wb.addWorksheet('Copy').model = {...wb.getWorksheet('Data').model, name: 'Copy'};
    wb.addWorksheet('New');
    wb.removeWorksheet('Report');
    const file = await inFile(wb, 'd.xlsm');
    expectMacros(file);
    expect(codeNames(file).filter(Boolean)).to.deep.equal(['EstaPastaDeTrabalho', 'Plan1']);
  });

  it('go to another workbook with the model', async () => {
    const other = new ExcelJS.Workbook();
    other.model = (await load(await withMacros())).model;
    expectMacros(await inFile(other, 'e.xlsm'));
  });

  it('are not what another part says that it is', async () => {
    const wb = await load(await withMacros({parts: {'xl/vbaProject.bin': [VBA, 'application/octet-stream']}}));
    const file = await inFile(wb, 'f.xlsm');
    expect(file.names.join()).not.to.match(/vba/i);
  });
});
