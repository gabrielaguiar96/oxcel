// The macros of an .xls are in a folder of it, and in an .xlsm the same folder is a file of its own.
//
// data/xls/macros.xlsm has a small project that was written by hand, and LibreOffice made macros.xls
// of it, with a project that LibreOffice wrote.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');
const cfb = require('./cfb');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;
const DATA = path.join(__dirname, 'data/xls');
const MACRO_TYPE = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';

const load = async bytes => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook;
};
const partsOf = async bytes => {
  const zip = await JSZip.loadAsync(bytes);
  const parts = {};
  await Promise.all(
    Object.keys(zip.files).map(async name => {
      parts[name] = await zip.files[name].async(/\.(xml|rels)$/.test(name) ? 'string' : 'nodebuffer');
    })
  );
  return parts;
};
const save = async (workbook, options = {macros: true}) => partsOf(await workbook.xlsx.writeBuffer(options));
const warningsOf = workbook => workbook.warnings.map(({feature, count}) => [feature, count]);
const codeNamesOf = parts =>
  ['workbook', 'worksheets/sheet1', 'worksheets/sheet2'].map(
    name => (/<(?:workbookPr|sheetPr)[^>]* codeName="([^"]*)"/.exec(parts[`xl/${name}.xml`]) || [])[1]
  );

// the text of a module. [MS-OVBA] 2.4.1
const unpack = bytes => {
  const out = [];
  for (let at = 1; at < bytes.length; ) {
    const head = bytes.readUInt16LE(at);
    const end = Math.min(at + (head & 0xfff) + 3, bytes.length); // eslint-disable-line no-bitwise
    const start = out.length;
    at += 2;
    while (at < end) {
      const flags = bytes[at++];
      for (let i = 0; i < 8 && at < end; i++) {
        if (!(Math.floor(flags / 2 ** i) % 2)) {
          out.push(bytes[at++]);
        } else {
          const token = bytes.readUInt16LE(at);
          const bits = 16 - Math.max(4, Math.ceil(Math.log2(out.length - start)));
          const from = out.length - Math.floor(token / 2 ** bits) - 1;
          for (let k = 0; k < (token % 2 ** bits) + 3; k++) out.push(out[from + k]);
          at += 2;
        }
      }
    }
  }
  return Buffer.from(out).toString('latin1');
};

const codeName = name => record(0x1ba, X.text16(name));
const FORM = {f: Buffer.from('a form'), o: Buffer.alloc(0), '\u0003VBFrame': Buffer.from('VERSION 5.00\r\n'), i05: {f: Buffer.alloc(4095, 5)}};
const project = (more = {}, modules = {}) => ({
  VBA: {dir: Buffer.from([1, 2, 3]), _VBA_PROJECT: Buffer.alloc(64, 1), ThisWorkbook: Buffer.alloc(65, 2), Лист1: Buffer.alloc(4096, 3), ...modules},
  PROJECT: Buffer.from('ID="{0}"\r\n'),
  ...more,
});
const sheets = [
  {name: 'Data', records: [codeName('Лист1'), X.number(0, 0, 1)]},
  {name: 'Other', records: [codeName('Other_Sheet')]},
];
const file = (macros, {globals = [], ...more} = {}) =>
  X.container({
    Workbook: X.stream({sheets, globals: [X.font('Arial'), X.xf(), codeName('ThisWorkbook'), ...globals]}),
    _VBA_PROJECT_CUR: macros,
    ...more,
  });

// all that is in a folder, with the way to it
const flat = (folder, before = '') =>
  Object.keys(folder).reduce(
    (all, name) =>
      Object.assign(all, Buffer.isBuffer(folder[name]) ? {[before + name]: folder[name]} : flat(folder[name], `${before + name}/`)),
    {}
  );
const expectSame = (bytes, expected) => {
  const {files} = cfb(bytes);
  expect(Object.keys(files).sort()).to.deep.equal(Object.keys(expected).sort());
  Object.keys(expected).forEach(name => expect(files[name].equals(expected[name]), name).to.equal(true));
};
// changes the entry of a stream or folder
const patch = (bytes, name, at, value) => {
  const place = bytes.lastIndexOf(cat(Buffer.from(name, 'utf16le'), u16(0)));
  bytes.writeUInt32LE(value, place + at);
  return bytes;
};

describe('the macros of an .xls', () => {
  if (!engine || engine.name !== 'rust') return;

  it('of LibreOffice: the .xlsm has the same modules as the original', async () => {
    const original = await partsOf(fs.readFileSync(path.join(DATA, 'macros.xlsm')));
    const workbook = await load(fs.readFileSync(path.join(DATA, 'macros.xls')));
    expect(workbook.warnings).to.deep.equal([]);
    const parts = await save(workbook);
    const [before, after] = [original, parts].map(({'xl/vbaProject.bin': bytes}) => cfb(bytes).files);
    const linesOf = bytes => unpack(bytes).split('\r\n').filter(line => line && !line.startsWith('Attribute'));
    ['Prices', 'DataCode'].forEach(name => {
      expect(linesOf(after[`VBA/${name}`])).to.deep.equal(linesOf(before[`VBA/${name}`]));
    });
    expect(linesOf(after['VBA/Prices'])).to.include('    Range("B1").Value = "Olá"');
    expect(after.PROJECT.toString()).to.include('Module=Prices');
  });

  it('go to a file with macros, byte for byte, and the sheets have their names in the code', async () => {
    const macros = project({UserForm1: FORM, PROJECTwm: Buffer.alloc(100000, 7)});
    const workbook = await load(file(macros));
    expect(workbook.warnings).to.deep.equal([]);
    const parts = await save(workbook);
    expectSame(parts['xl/vbaProject.bin'], flat(macros));
    expect(parts['[Content_Types].xml']).to.include(MACRO_TYPE);
    expect(parts['xl/_rels/workbook.xml.rels']).to.include('Target="vbaProject.bin"');
    expect(codeNamesOf(parts)).to.deep.equal(['ThisWorkbook', 'Лист1', 'Other_Sheet']);

    const again = await save(await load(await workbook.xlsx.writeBuffer({macros: true})));
    expectSame(again['xl/vbaProject.bin'], flat(macros));
    expect(codeNamesOf(again)).to.deep.equal(['ThisWorkbook', 'Лист1', 'Other_Sheet']);
  });

  it('an .xlsx does not get them', async () => {
    const parts = await save(await load(file(project())), {});
    expect(Object.keys(parts).filter(name => /vba/i.test(name))).to.deep.equal([]);
    expect(codeNamesOf(parts)).to.deep.equal([undefined, undefined, undefined]);
    expect(parts['[Content_Types].xml']).to.not.include('macroEnabled');
  });

  it('a folder keeps the program it is of, and its dates', async () => {
    const bytes = file(project({UserForm1: FORM}));
    [80, 84, 88, 92, 96, 100, 104, 108, 112].forEach((at, i) => patch(bytes, 'UserForm1', at, 0x01020304 * (i + 1)));
    const {abouts} = cfb((await save(await load(bytes)))['xl/vbaProject.bin']);
    expect(abouts.UserForm1).to.equal(u32(...[1, 2, 3, 4, 5, 6, 7, 8, 9].map(i => 0x01020304 * i)).toString('hex'));
  });

  it('any number of modules', async function() {
    this.timeout(20000);
    for (const count of [0, 1, 2, 3, 6, 7, 8, 300]) {
      const modules = {};
      for (let i = 0; i < count; i++) modules[`Módulo${i}${'x'.repeat(i % 5)}`] = Buffer.alloc(i * 3, i);
      const macros = project({}, modules);
      // eslint-disable-next-line no-await-in-loop
      const parts = await save(await load(file(macros)));
      expectSame(parts['xl/vbaProject.bin'], flat(macros));
    }
  });

  it('a project of more than 7 MB, whose table has a list of its own', async function() {
    this.timeout(20000);
    const big = Buffer.alloc(1 << 20, 'module'); // eslint-disable-line no-bitwise
    const modules = {};
    for (let i = 0; i < 9; i++) modules[`Big${i}`] = i ? Buffer.alloc(4096) : big;
    const bytes = file(project({}, modules));
    // all of them have the sectors of the first one
    const place = bytes.lastIndexOf(cat(Buffer.from('Big0', 'utf16le'), u16(0)));
    for (let i = 1; i < 9; i++) {
      patch(bytes, `Big${i}`, 116, bytes.readUInt32LE(place + 116));
      patch(bytes, `Big${i}`, 120, big.length);
      modules[`Big${i}`] = big;
    }
    const parts = await save(await load(bytes));
    expect(parts['xl/vbaProject.bin'].readUInt32LE(72)).to.equal(1);
    expectSame(parts['xl/vbaProject.bin'], flat(project({}, modules)));
  });

  it('macros of Excel 95 next to them are the same ones', async () => {
    const workbook = await load(file(project(), {_VBA_PROJECT: {VBA: {dir: Buffer.from('old')}}}));
    expect(workbook.warnings).to.deep.equal([]);
  });

  describe('the signature', () => {
    // a list of properties with one number
    const properties = (id, value) =>
      cat(u16(0xfffe, 0), u32(0), Buffer.alloc(16), u32(1), Buffer.alloc(16), u32(48), u32(16 + value.length, 1, id, 16), value);
    const signature = cat(u32(5, 44, 3, 49, 0, 52, 0, 0, 54), Buffer.from('signsto'), Buffer.alloc(5));
    const blob = (bytes, size = bytes.length) => cat(u16(0x41, 0), u32(size + 8, size, 8), bytes);
    const read = async value => {
      const workbook = await load(file(project(), {'\u0005DocumentSummaryInformation': properties(0x18, value)}));
      expect(workbook.warnings).to.deep.equal([]);
      return save(workbook);
    };

    it('is a file next to the macros', async () => {
      const parts = await read(blob(signature));
      expect(parts['xl/vbaProjectSignature.bin'].equals(signature)).to.equal(true);
      expect(parts['xl/_rels/vbaProject.bin.rels']).to.match(/relationships\/vbaProjectSignature" Target="vbaProjectSignature.bin"/);
      expect(parts['[Content_Types].xml']).to.include('application/vnd.ms-office.vbaProjectSignature');
    });

    it('is not there if it is cut or has places outside', async () => {
      const outside = Buffer.from(signature);
      outside.writeUInt32LE(0xffffffff, 4);
      const before = Buffer.from(signature);
      before.writeUInt32LE(2, 4);
      const values = [blob(signature, 9999), blob(outside), blob(before), blob(Buffer.alloc(3)), u16(0x41), u32(30, 4, 0, 0, 0)];
      for (const value of values) {
        // eslint-disable-next-line no-await-in-loop
        expect(await read(value)).to.not.have.property('xl/vbaProjectSignature.bin');
      }
    });
  });

  describe('names', () => {
    const name = (flags, text, tokens = Buffer.alloc(0)) =>
      record(0x18, u16(flags), u8(0, text.length), u16(tokens.length, 0, 0), u32(0), u8(0), Buffer.from(text, 'latin1'), tokens);

    it('a function of VBA needs no name, and one of a macro sheet is in the warnings', async () => {
      const names = [name(0x38e, 'WithTax'), name(0xe, 'Greet', cat(u8(0x1c, 0x1d)))];
      const workbook = await load(file(project(), {globals: names}));
      expect(workbook.warnings).to.deep.equal([]);
      expect(workbook.definedNames.model).to.deep.equal([]);
      expect(warningsOf(await load(file(project(), {globals: [name(8, 'Old')]})))).to.deep.equal([['definedNames', 1]]);
      expect(warningsOf(await load(X.file([], {globals: [X.font('Arial'), X.xf(), ...names]})))).to.deep.equal([['definedNames', 2]]);
    });
  });

  it('may still use the old name of one that has a new name', async () => {
    const own = record(0x18, u16(0), u8(0, 7), u16(3, 0, 0), u32(0), u8(0), Buffer.from('TAX2010'), u8(0x1e, 5, 0));
    expect(warningsOf(await load(file(project(), {globals: [own]})))).to.deep.equal([['renamedNames', 1]]);
    expect(warningsOf(await load(X.file([], {globals: [X.font('Arial'), X.xf(), own]})))).to.deep.equal([]);
  });

  describe('damaged and hostile files', () => {
    const lost = async bytes => {
      const workbook = await load(bytes);
      expect(warningsOf(workbook)).to.deep.equal([['macros', 1]]);
      expect(await save(workbook, {})).to.not.have.property('xl/vbaProject.bin');
    };

    it('a folder without a project', async () => {
      await lost(file(null));
      await lost(file({VBA: {dir: Buffer.from('x')}}));
      await lost(file({PROJECT: Buffer.from('x')}));
    });

    it('a folder that is in itself', async () => {
      const bytes = file(project({UserForm1: FORM}));
      const child = bytes.readUInt32LE(bytes.lastIndexOf(Buffer.from('_VBA_PROJECT_CUR', 'utf16le')) + 76);
      await lost(patch(bytes, 'UserForm1', 76, child));
    });

    it('folders in folders in folders', async () => {
      let folder = {f: Buffer.from('x')};
      for (let i = 0; i < 500; i++) folder = {a: folder};
      await lost(file(project({folder})));
    });

    it('many folders that have the same big stream', async () => {
      const {OXCEL_MAX_UNPACKED_MB: before} = process.env;
      const modules = {Big0: Buffer.alloc(1 << 20)}; // eslint-disable-line no-bitwise
      for (let i = 1; i < 200; i++) modules[`Big${i}`] = Buffer.alloc(4096);
      const bytes = file(project({}, modules));
      const start = bytes.readUInt32LE(bytes.lastIndexOf(cat(Buffer.from('Big0', 'utf16le'), u16(0))) + 116);
      for (let i = 1; i < 200; i++) {
        patch(bytes, `Big${i}`, 116, start);
        patch(bytes, `Big${i}`, 120, modules.Big0.length);
      }
      process.env.OXCEL_MAX_UNPACKED_MB = '50';
      try {
        const error = await load(bytes).then(() => undefined, reason => reason);
        expect(error && error.message).to.match(/the limit is 50 MB/);
      } finally {
        if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
        else process.env.OXCEL_MAX_UNPACKED_MB = before;
      }
    });
  });
});
