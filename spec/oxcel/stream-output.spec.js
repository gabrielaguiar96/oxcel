// When WorkbookWriter gives its bytes away, and what it does if nobody can take them.
const {Writable} = require('stream');
const zlib = require('zlib');
const {parts} = require('./oracle');

const ExcelJS = verquire('exceljs');

const wait = ms => new Promise(resolve => setTimeout(resolve, ms));

// a destination that is always ready
const sink = () => {
  const chunks = [];
  const stream = new Writable({
    write(chunk, encoding, callback) {
      chunks.push(chunk);
      callback();
    },
  });
  return {stream, bytes: () => Buffer.concat(chunks)};
};

// the XML of the first sheet in a file that is not complete yet
const xmlSoFar = bytes => {
  const name = 'xl/worksheets/sheet1.xml';
  const at = bytes.indexOf(name);
  if (at < 0) return '';
  return zlib.inflateRawSync(bytes.subarray(at + name.length), {finishFlush: zlib.constants.Z_SYNC_FLUSH}).toString();
};

const until = async (check, ms = 5000) => {
  for (const end = Date.now() + ms; Date.now() < end; ) {
    if (check()) return true;
    await wait(20);
  }
  return check();
};

describe('WorkbookWriter, the bytes on their way', function() {
  this.timeout(30000);

  // the second one is for zlib alone, so the rows go as text
  [undefined, {zlib: {level: 1, memLevel: 8}}].forEach(zip => {
    const title = zip ? ', with zlib options' : '';

    it(`sends most of the rows before the end${title}`, async () => {
      const {stream, bytes} = sink();
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, zip});
      const ws = wb.addWorksheet('a');
      for (let i = 1; i <= 10000; i++) {
        ws.addRow(['text', i, i * 7]).commit();
        if (i % 100 === 0) await new Promise(setImmediate);
      }
      expect(await until(() => xmlSoFar(bytes()).includes('<row r="8000"'), 300)).to.equal(true);
      await wb.commit();
      const xml = (await parts(bytes()))['xl/worksheets/sheet1.xml'].toString();
      expect(xml.match(/<row /g).length).to.equal(10000);
    });

    it(`sends a committed row if the next one takes long${title}`, async () => {
      const {stream, bytes} = sink();
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, zip});
      const ws = wb.addWorksheet('a');
      ws.addRow(['first']).commit();
      expect(await until(() => xmlSoFar(bytes()).includes('first'))).to.equal(true);
      ws.addRow(['second']).commit();
      expect(await until(() => xmlSoFar(bytes()).includes('second'))).to.equal(true);
      ws.addRow(['third']);
      await wb.commit();
      const book = new ExcelJS.Workbook();
      await book.xlsx.load(bytes());
      expect(book.getWorksheet('a').getColumn(1).values.slice(1)).to.deep.equal(['first', 'second', 'third']);
    });
  });

  it('keeps a small sheet in one piece', async () => {
    const {stream, bytes} = sink();
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    wb.addWorksheet('a').addRow([1]).commit();
    await wb.commit();
    const file = bytes();
    const at = file.indexOf('xl/worksheets/sheet1.xml') - 30;
    // no flag that says that the sizes come later
    expect(file.readUInt16LE(at + 6) & 8).to.equal(0);
  });

  it('sends many rows only after a slow destination took the others', async () => {
    let open = null;
    const chunks = [];
    const stream = new Writable({
      highWaterMark: 1,
      write(chunk, encoding, callback) {
        chunks.push(chunk);
        if (open) callback();
        else open = callback;
      },
    });
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    const ws = wb.addWorksheet('a');
    for (let i = 0; i < 30; i++) {
      ws.addRow([i]).commit();
      await wait(50);
    }
    open();
    await wb.commit();
    const xml = (await parts(Buffer.concat(chunks)))['xl/worksheets/sheet1.xml'].toString();
    expect(xml.match(/<row /g).length).to.equal(30);
  });
});
