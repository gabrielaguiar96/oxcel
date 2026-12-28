// Excel encrypts an .xls if its workbook is protected, with a password that it tries by itself
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const X = require('./xls-file');
const {WAYS, PASSWORD, newer, encrypt, together} = require('./xls-password');

const ExcelJS = verquire('exceljs');
const {readRows, listSheets} = ExcelJS;
const {engine} = verquire('engine');

const {u8, u16, u32, cat, record} = X;
const DATA = path.join(__dirname, 'data/xls');
const LEFT = {allowIncomplete: true};

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const errorOf = (bytes, options) => load(bytes, options).then(() => ({message: 'no error'}), error => error);
// all that is there, and the new file
const allOf = async (bytes, options) => {
  const workbook = await load(bytes, options);
  Object.assign(workbook, {created: new Date(0), modified: new Date(0)});
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const parts = {};
  const read = async name => {
    const data = await zip.file(name).async('nodebuffer');
    // a shape gets another number each time
    parts[name] = Buffer.from(data.toString('latin1').replace(/(creationId [^>]*id=")[^"]*/g, '$1'), 'latin1').toString('base64');
  };
  await Promise.all(Object.keys(zip.files).map(read));
  return {warnings: workbook.warnings, model: JSON.stringify(workbook.model), parts};
};
const rowsOf = async bytes => {
  const all = [];
  for await (const {rows} of readRows(bytes)) all.push(...rows);
  return all;
};
const lock = (stream, way, more) => X.container({Workbook: encrypt(stream, WAYS[way]()), ...more});
const GOOD = Object.keys(WAYS).filter(way => !way.startsWith('another'));
const GLOBALS = [X.font('Arial'), X.xf()];
const many = count => Array.from({length: count}, (_, i) => X.number(i, 0, i / 3));

(engine && engine.name === 'rust' ? describe : describe.skip)('an .xls with the password that Excel tries by itself', () => {
  it('of LibreOffice is the same as without it', async () => {
    const [locked, open] = ['objects-password.xls', 'objects.xls'].map(name => fs.readFileSync(path.join(DATA, name)));
    expect(await allOf(locked)).to.deep.equal(await allOf(open));
  });

  // images, comments, charts and texts that go on in other records
  ['objects', 'charts', 'rules', 'page', 'controls', 'shapes'].forEach(name =>
    it(`${name}.xls is the same after each way to encrypt it`, async () => {
      const stream = X.workbookOf(fs.readFileSync(path.join(DATA, `${name}.xls`)));
      const open = await allOf(X.container({Workbook: stream}));
      for (const way of GOOD) {
        const locked = await allOf(lock(stream, way));
        expect(locked, way).to.deep.equal(open);
      }
    })
  );

  it('of Excel 95, and one that is not in a container', async () => {
    const records = [X.number(0, 0, 1.5), record(0x204, u16(1, 0, 0, 3), Buffer.from('abc'))];
    const font = record(0x31, u16(200, 0, 0x7fff, 400, 0), u8(0, 0, 0, 0, 5), Buffer.from('Arial'));
    const stream = X.stream({version: 0x500, globals: [font, record(0xe0, u16(0, 0, 1, 0x20), Buffer.alloc(8))], sheets: [{name: 'a', records}]});
    const locked = encrypt(stream, WAYS['xor of Excel 95']());
    for (const bytes of [X.container({Book: locked}), locked]) {
      const [sheet] = (await load(bytes)).worksheets;
      expect([sheet.name, sheet.getCell('A1').value, sheet.getCell('A2').value]).to.deep.equal(['a', 1.5, 'abc']);
    }
  });

  it('keeps the protection of the workbook, and what is after what nobody encrypts', async () => {
    const globals = [record(0x86), ...GLOBALS, record(0xe1, u16(1200)), record(0x12, u16(1)), record(0x13, u16(0xbeef))];
    // a link, that some old notes say is not encrypted
    const link = record(0x1b8, u16(0, 0, 0, 0), Buffer.from('d0c9ea79f9bace118c8200aa004ba90b', 'hex'), u32(2, 8, 2), Buffer.from('B2\0\0', 'utf16le').subarray(2));
    const stream = X.stream({globals, sheets: [{name: 'é'.repeat(20), records: [...many(300), link]}]});
    const open = await allOf(X.container({Workbook: stream}));
    for (const way of GOOD) {
      const all = await allOf(lock(stream, way));
      expect(all, way).to.deep.equal(open);
      const text = Buffer.from(all.parts['xl/workbook.xml'], 'base64').toString();
      expect(text.match(/<workbookProtection[^>]*>/)[0]).to.equal('<workbookProtection workbookPassword="BEEF" lockStructure="1"/>');
    }
  });

  it('readRows and listSheets read it too', async () => {
    const sheets = [{name: 'a', records: many(500)}, {name: 'b', state: 1, records: [X.number(0, 0, 7)]}];
    const stream = X.stream({globals: GLOBALS, sheets});
    const open = X.container({Workbook: stream});
    for (const way of GOOD) {
      expect(await rowsOf(lock(stream, way)), way).to.deep.equal(await rowsOf(open));
      expect(await listSheets(lock(stream, way)), way).to.deep.equal(await listSheets(open));
    }
  });

  it('gives an error for another password, and for a way that is not known', async () => {
    const stream = X.stream({globals: GLOBALS, sheets: [{name: 'a', records: many(3)}]});
    const passes = [u16(0, 0, 0), u16(0, 0xb359, 0x9a0b), u16(0xb359, 0x9a0b), u16(1), u16(1, 1), u16(1, 9, 1), u8(1), Buffer.alloc(0)];
    const {pass} = newer(PASSWORD, 128);
    passes.push(pass.subarray(0, 40), pass.subarray(0, -1), cat(pass.subarray(0, 10), u32(0xffffffff), pass.subarray(14)));
    [0, 8, 41, 136, 0xffffffff].forEach(bits => passes.push(cat(pass.subarray(0, 30), u32(bits), pass.subarray(34))));
    const files = ['another password', 'another password, newer'].map(way => lock(stream, way));
    files.push(...passes.map(own => X.container({Workbook: X.stream({globals: [record(0x2f, own), ...GLOBALS], sheets: [{name: 'a', records: many(3)}]})})));
    for (const bytes of files) {
      for (const options of [undefined, LEFT]) {
        const {message, code} = await errorOf(bytes, options);
        expect(message).to.equal('The file has a password. Remove the password and try again');
        expect(code).to.equal('OXCEL_PASSWORD');
      }
    }
  });

  it('gives what is left of a file that ends too early', async () => {
    const sheets = [{name: 'a', records: many(600)}, {name: 'b', records: many(600)}];
    const stream = X.stream({globals: GLOBALS, sheets});
    const size = way => encrypt(stream, WAYS[way]()).length - stream.length;
    for (const way of GOOD) {
      // in the middle of a record of the second sheet
      const cut = bytes => bytes.subarray(0, 512 + 512 * 25);
      const locked = await load(cut(lock(stream, way)), LEFT);
      // the same places without a password
      const globals = [record(0xe2, Buffer.alloc(size(way) - 4)), ...GLOBALS];
      const open = await load(cut(X.container({Workbook: X.stream({globals, sheets})})), LEFT);
      const [a, b] = locked.worksheets;
      expect(a.rowCount, way).to.equal(600);
      expect(b.rowCount, way).to.be.within(50, 599);
      b.eachRow((row, i) => expect(row.getCell(1).value, `${way} ${i}`).to.equal((i - 1) / 3));
      expect(locked.warnings, way).to.deep.equal(open.warnings);
      expect(locked.model.sheets, way).to.deep.equal(open.model.sheets);
      expect((await errorOf(cut(lock(stream, way)))).message, way).to.match(/^The \.xls file is damaged/);
    }
  });

  it('a record with a wrong size does not touch the next sheet', async () => {
    const wrong = X.number(0, 0, 5);
    wrong.writeUInt16LE(9000, 2);
    const sheets = [{name: 'a', records: [...many(5), wrong]}, {name: 'b', records: many(5)}];
    const stream = X.stream({globals: GLOBALS, sheets});
    for (const way of GOOD) {
      const workbook = await load(lock(stream, way), LEFT);
      expect(workbook.getWorksheet('b').getColumn(1).values.slice(1), way).to.deep.equal([0, 1 / 3, 2 / 3, 1, 4 / 3]);
    }
  });

  describe('and its properties', () => {
    const texts = pairs => {
      const values = pairs.map(([, text]) => cat(u32(30, text.length + 1), Buffer.from(`${text}\0`), Buffer.alloc(-(text.length + 1) & 3)));
      let at = 8 + pairs.length * 8;
      const list = pairs.map(([id], i) => {
        const place = u32(id, at);
        at += values[i].length;
        return place;
      });
      return cat(u16(0xfffe, 0, 6, 2), Buffer.alloc(16), u32(1), Buffer.alloc(16), u32(48), u32(at, pairs.length), ...list, ...values);
    };
    const SUMMARY = '\u0005SummaryInformation';
    const MORE = '\u0005DocumentSummaryInformation';
    const parts = {[SUMMARY]: texts([[2, 'A title'], [4, 'Someone']]), [MORE]: texts([[15, 'A company']])};
    const stream = X.stream({globals: GLOBALS, sheets: [{name: 'a', records: many(3)}]});
    const ALL = ['A title', 'Someone', 'A company'];
    const propsOf = ({title, creator, company}) => [title, creator, company];

    it('are read if they are not encrypted', async () => {
      for (const way of GOOD) expect(propsOf(await load(lock(stream, way, parts))), way).to.deep.equal(ALL);
      // and something else is
      const way = newer(PASSWORD, 128);
      const workbook = await load(X.container({Workbook: encrypt(stream, way), encryption: together({Ctls: Buffer.from('a control')}, way), ...parts}));
      expect(propsOf(workbook)).to.deep.equal(ALL);
      expect(workbook.warnings).to.deep.equal([]);
    });

    it('are read if they are encrypted, in a stream with others', async () => {
      for (const bits of [40, 56, 128]) {
        const way = newer(PASSWORD, bits, 4);
        const encryption = together({Ctls: Buffer.from('a control'), ...parts}, way);
        // the one that is there to read has nothing
        const workbook = await load(X.container({Workbook: encrypt(stream, way), encryption, [MORE]: texts([])}));
        expect(propsOf(workbook), bits).to.deep.equal(ALL);
        expect(workbook.warnings).to.deep.equal([]);
      }
    });

    it('give a warning if they are damaged, and the cells are there', async () => {
      const way = newer(PASSWORD, 128, 4);
      const good = together(parts, way);
      const wrong = [
        [Buffer.alloc(0), 2],
        [cat(u32(0xffffffff, 0xffffffff), good.subarray(8)), 2],
        [cat(good.subarray(0, 4), u32(20), good.subarray(8)), 2],
        [cat(good.subarray(0, 8), Buffer.alloc(9), good.subarray(17)), 1],
        [together({[SUMMARY]: parts[SUMMARY]}, way), 1],
      ];
      for (const [encryption, count] of wrong) {
        const workbook = await load(X.container({Workbook: encrypt(stream, way), encryption}));
        expect(workbook.warnings.map(({feature, count: own}) => [feature, own])).to.deep.equal([['properties', count]]);
        expect(workbook.worksheets[0].getCell('A3').value).to.equal(2 / 3);
      }
    });
  });

  it('takes time as its size, whatever it says', async () => {
    // a list of many sheets that are in the same places, and records without anything
    const bounds = Array.from({length: 60000}, (_, i) => record(0x85, u32(i * 8), u8(0, 0), X.text8(`s${i}`)));
    const empty = Buffer.alloc(4 << 20);
    const bytes = cat(X.BOF(5), ...GLOBALS, ...bounds, empty);
    const locked = X.container({Workbook: encrypt(bytes, WAYS.xor())});
    const start = Date.now();
    expect((await errorOf(locked)).message).not.to.equal('no error');
    expect(Date.now() - start).to.be.below(5000);
  });
});
