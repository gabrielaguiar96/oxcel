// When WorkbookWriter gives its bytes away, and what it does if nobody can take them.
const fs = require('fs');
const os = require('os');
const path = require('path');
const v8 = require('v8');
const vm = require('vm');
const {PassThrough, Writable} = require('stream');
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

// the XML of a sheet in a file that is not complete yet
const xmlSoFar = (bytes, id = 1) => {
  const name = `xl/worksheets/sheet${id}.xml`;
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

  it('sends the rows of a sheet as soon as the one before it ends', async () => {
    const {stream, bytes} = sink();
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    const first = wb.addWorksheet('a');
    const second = wb.addWorksheet('b');
    second.addRow(['second']).commit();
    await wait(700);
    expect(xmlSoFar(bytes(), 2)).to.equal('');
    first.commit();
    expect(await until(() => xmlSoFar(bytes(), 2).includes('second'), 300)).to.equal(true);
    await wb.commit();
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(bytes());
    expect(book.getWorksheet('b').getCell('A1').value).to.equal('second');
  });

  describe('a workbook that nobody commits', () => {
    // the second sheet waits for the first one, or for the destination
    const start = stream => {
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useStyles: true});
      const [a, b] = [wb.addWorksheet('a'), wb.addWorksheet('b')];
      a.addRow([1]).commit();
      for (let i = 0; i < 100; i++) b.addRow([i, `t${i}`]).commit();
      return wb;
    };

    it('has no clock after some time, nor if the destination closes', async () => {
      const {setTimeout: set, clearTimeout: clear} = global;
      const clocks = new Set();
      global.setTimeout = (f, ms, ...args) => {
        const clock = set(() => {
          clocks.delete(clock);
          f(...args);
        }, ms);
        clocks.add(clock);
        return clock;
      };
      global.clearTimeout = clock => {
        clocks.delete(clock);
        clear(clock);
      };
      try {
        const stream = new PassThrough();
        const wb = start(stream);
        expect(clocks.size).to.be.above(0);
        stream.destroy();
        await new Promise(resolve => set(resolve, 50));
        expect(clocks.size).to.equal(0);
        wb.getWorksheet('b').addRow(['late']).commit();
        expect(clocks.size).to.equal(0);

        start(new PassThrough());
        expect(clocks.size).to.be.above(0);
        await new Promise(resolve => set(resolve, 700));
        expect(clocks.size).to.equal(0);
      } finally {
        global.setTimeout = set;
        global.clearTimeout = clear;
      }
    });

    // the one of Bun does not promise to find all of them
    (process.versions.bun ? it.skip : it)('leaves the memory', async () => {
      v8.setFlagsFromString('--expose-gc');
      const gc = vm.runInNewContext('gc');
      let count = 20;
      const registry = new global.FinalizationRegistry(() => count--);
      (() => {
        for (let i = 0; i < 20; i++) {
          const wb = start(new PassThrough());
          registry.register(wb);
          if (i % 2) wb.stream.destroy();
        }
      })();
      await until(() => {
        gc();
        return count === 0;
      });
      expect(count).to.equal(0);
    });
  });

  const DEADLINE = 'nothing happened';
  // what a promise says in the end, as text
  const outcome = promise =>
    Promise.race([promise.then(() => 'done', error => error.message), wait(3000).then(() => DEADLINE)]);

  it('commit fails if the file cannot be made', async () => {
    const filename = path.join(os.tmpdir(), 'oxcel-no-such-folder', 'a.xlsx');
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({filename});
    wb.addWorksheet('a').addRow([1]).commit();
    await wait(100); // the error is there before the commit
    expect(await outcome(wb.commit())).to.match(/ENOENT/);
  });

  it('commit fails if the destination failed before it', async () => {
    const stream = new PassThrough();
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    wb.addWorksheet('a').addRow([1]).commit();
    stream.destroy(new Error('the disk is full'));
    await wait(20);
    expect(await outcome(wb.commit())).to.equal('the disk is full');
  });

  // so it is when somebody stops a download
  [true, false].forEach(isBefore => {
    it(`commit fails if the destination closes ${isBefore ? 'before' : 'during'} it`, async () => {
      const stream = new PassThrough();
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
      const ws = wb.addWorksheet('a');
      for (let i = 0; i < 20000; i++) ws.addRow([i, Math.random()]).commit();
      if (isBefore) {
        stream.destroy();
        await wait(20);
      }
      const result = outcome(wb.commit());
      await wait(100);
      stream.destroy();
      expect(await result).to.match(/closed/);
    });
  });

  it('commit fails if the destination was closed from the start', async () => {
    const stream = new PassThrough();
    stream.destroy();
    await wait(20);
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    wb.addWorksheet('a').addRow([1]).commit();
    expect(await outcome(wb.commit())).to.match(/closed/);
  });

  it('writes to a file and to memory as before', async () => {
    const filename = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-')), 'a.xlsx');
    for (const options of [{filename}, {}]) {
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter(options);
      wb.addWorksheet('a').addRow([1]).commit();
      expect(await outcome(wb.commit())).to.equal('done');
      const book = new ExcelJS.Workbook();
      await book.xlsx.load(options.filename ? fs.readFileSync(filename) : wb.stream.read());
      expect(book.getWorksheet('a').getCell('A1').value).to.equal(1);
    }
  });

  describe('a destination that is slower than the rows', () => {
    // takes nothing until `open`
    const gate = () => {
      const chunks = [];
      let isOpen = false;
      let resume = null;
      const stream = new Writable({
        highWaterMark: 1024,
        write(chunk, encoding, callback) {
          chunks.push(chunk);
          if (isOpen) callback();
          else resume = callback;
        },
      });
      return {
        stream,
        bytes: () => Buffer.concat(chunks),
        open() {
          isOpen = true;
          if (resume) resume();
        },
      };
    };
    const row = i => Array.from({length: 20}, (_, c) => (i * 7919 + c * 31) % 1e6);
    // adds rows until one says stop, or there are `most`
    const addUntilFull = async (ws, most) => {
      for (let i = 1; i <= most; i++) {
        if (ws.addRow(row(i)).commit() === false) return i;
        if (i % 100 === 0) await new Promise(setImmediate);
      }
      return most;
    };

    it('commit of a row says when to wait, and waitForDrain waits', async () => {
      const {stream, bytes, open} = gate();
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
      const ws = wb.addWorksheet('a');
      expect(ws.addRow([1]).commit()).to.equal(true);
      let count = 0;
      let waiting;
      let isDone;
      // where packing is slow, the rows can be many before the way out is full: then there is room again
      do {
        count += await addUntilFull(ws, 100000);
        waiting = wb.waitForDrain().then(() => true);
        isDone = await Promise.race([waiting, wait(200)]);
      } while (isDone && count < 100000);
      expect(isDone).to.equal(undefined);
      expect(count).to.be.below(100000);
      open();
      await waiting;
      expect(ws.addRow([2]).commit()).to.equal(true);
      await wb.commit();
      const xml = (await parts(bytes()))['xl/worksheets/sheet1.xml'].toString();
      expect(xml.match(/<row /g).length).to.equal(count + 2);
    });

    it('waitForDrain does not wait if there is room, nor for a sheet that must wait for another', async () => {
      const {stream} = sink();
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
      expect(await outcome(wb.waitForDrain())).to.equal('done');
      wb.addWorksheet('open');
      const ws = wb.addWorksheet('b');
      for (let i = 0; i < 30000; i++) ws.addRow(row(i)).commit();
      expect(await outcome(wb.waitForDrain())).to.equal('done');
      await wb.commit();
    });

    it('waitForDrain fails if the destination does', async () => {
      const {stream} = gate();
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
      await addUntilFull(wb.addWorksheet('a'), 200000);
      const result = outcome(wb.waitForDrain());
      stream.destroy(new Error('it fell'));
      expect(await result).to.equal('it fell');
      expect(await outcome(wb.waitForDrain())).to.equal('it fell');
      expect(await outcome(wb.commit())).to.equal('it fell');
    });
  });
});
