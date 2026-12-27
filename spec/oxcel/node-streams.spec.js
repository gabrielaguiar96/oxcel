// The streams of the library next to those of ExcelJS, that are of `readable-stream` 3: the same events in the same
// order, the same waits and the same errors
const fs = require('fs');
const os = require('os');
const path = require('path');
const nodeStream = require('stream');
const oldStream = require('readable-stream');
const OriginalBuf = require('exceljs-original/lib/utils/stream-buf');
const {fileOf} = require('./files');

const StreamBuf = verquire('utils/stream-buf');
const ExcelJS = verquire('exceljs');
const {WorkbookWriter, WorkbookReader} = ExcelJS.stream.xlsx;

const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
// turns of the event loop, that come in the same order in each run
const turns = async count => {
  for (let i = 0; i < count; i++) await new Promise(resolve => setImmediate(resolve));
};
const EVENTS = ['pipe', 'unpipe', 'data', 'readable', 'end', 'finish', 'close', 'error', 'drain'];

const textOf = item => {
  if (Buffer.isBuffer(item)) return `${item.length} bytes ${item.toString('latin1', 0, 20)}`;
  return item instanceof Error ? item.message : String(item);
};

// Runs the same with both and compares all that happens. `run` gets a StreamBuf and `note`
const same = async (run, options) => {
  const [ours, theirs] = await Promise.all(
    [StreamBuf, OriginalBuf].map(async Buf => {
      const list = [];
      const note = (...what) => list.push(what.map(textOf).join(' '));
      const stream = new Buf(options);
      const {emit} = stream;
      stream.emit = function(name, ...args) {
        if (EVENTS.includes(name)) note('event', name, ...args.map(arg => (arg && arg.pipe ? 'a stream' : arg)));
        return emit.call(this, name, ...args);
      };
      const result = await Promise.race([Promise.resolve(run(stream, note)).catch(error => note('thrown', error)), pause(1000).then(() => 'never ends')]);
      if (result === 'never ends') note(result);
      note('at the end', stream.read());
      return list;
    })
  );
  expect(ours).to.deep.equal(theirs);
  return ours;
};

// takes a chunk after some time, and says how many wait at once
const slow = note => {
  let waiting = 0;
  return new nodeStream.Writable({
    highWaterMark: 4,
    write(chunk, encoding, callback) {
      note('takes', chunk, ++waiting);
      turns(2).then(() => {
        waiting--;
        callback();
      });
    },
    final(callback) {
      note('final');
      callback();
    },
  });
};

describe('StreamBuf on the streams of Node', () => {
  const file = path.join(os.tmpdir(), `oxcel-streams-${process.pid}`);
  before(() => fs.writeFileSync(file, Buffer.alloc(300000, 'abc')));
  after(() => fs.unlinkSync(file));

  const uses = {
    'write, read and end': async (stream, note) => {
      note(stream.write('one'), stream.read());
      await stream.write(Buffer.from('two'));
      note(stream.read(2));
      stream.end('three');
      note(stream.toBuffer());
    },
    'something that is no chunk': stream => stream.write({}),
    'a file that is piped into it': stream =>
      new Promise(resolve => {
        stream.on('finish', resolve);
        fs.createReadStream(file).pipe(stream);
      }),
    'pipe to a slow stream': async (stream, note) => {
      const out = slow(note);
      const end = new Promise(resolve => out.on('finish', resolve));
      stream.pipe(out);
      for (const text of ['a', 'bb', 'ccc', 'dddd', 'eeeee']) note('wrote', await stream.write(text, () => note('callback', text)));
      stream.end('last');
      await end;
    },
    'pipe to a slow stream, without a wait': async (stream, note) => {
      const out = slow(note);
      const end = new Promise(resolve => out.on('finish', resolve));
      stream.pipe(out);
      for (const text of ['a', 'bb', 'ccc', 'dddd', 'eeeee']) stream.write(text, () => note('callback', text));
      await pause(40);
      stream.end();
      await end;
    },
    'pipe after the content': async (stream, note) => {
      stream.write('content');
      const out = slow(note);
      const end = new Promise(resolve => out.on('finish', resolve));
      stream.pipe(out);
      await end;
    },
    'two pipes, and unpipe': async (stream, note) => {
      const [one, two] = [slow(note), slow(note)];
      stream.pipe(one);
      stream.pipe(two);
      await stream.write('to both');
      stream.unpipe(two);
      await stream.write('to one');
      stream.end();
      await pause(20);
    },
    'cork and uncork': async (stream, note) => {
      stream.pipe(slow(note));
      stream.cork();
      stream.write('a', () => note('callback'));
      stream.write('b');
      await pause(5);
      stream.uncork();
      stream.end();
      await pause(30);
    },
    'pause and resume': (stream, note) => {
      stream.pause();
      note(stream.isPaused());
      stream.write('a');
      stream.resume();
      note(stream.isPaused());
      stream.write('b');
    },
    destroy: async (stream, note) => {
      stream.write('a');
      note(stream.destroy() === stream, stream.destroyed);
      note('the same moment');
      await pause(5);
      stream.destroy();
      await pause(5);
    },
    'destroy with an error': async (stream, note) => {
      stream.on('error', error => note('listener', error));
      stream.destroy(new Error('mine'));
      await pause(5);
    },
    'destroy with a callback': async (stream, note) => {
      stream.destroy(new Error('mine'), error => note('callback', error));
      await pause(5);
    },
    'what Node looks at': (stream, note) => note(stream.readable, stream.writable, stream.closed, stream.errored, stream.writableNeedDrain, stream.writableEnded, stream.readableEnded, stream instanceof nodeStream.Stream, stream instanceof nodeStream.Readable, stream instanceof nodeStream.Writable),
    'pipeline to it': (stream, note) =>
      new Promise(resolve => {
        nodeStream.pipeline(fs.createReadStream(file), stream, error => {
          note('done', error);
          resolve();
        });
      }),
    'pipeline to it, with an error': (stream, note) =>
      new Promise(resolve => {
        stream.on('error', () => {});
        const input = new nodeStream.PassThrough();
        nodeStream.pipeline(input, stream, error => {
          note('done', error);
          setTimeout(resolve, 5);
        });
        input.write('some');
        setTimeout(() => input.destroy(new Error('mine')), 5);
      }),
    finished: (stream, note) =>
      new Promise(resolve => {
        nodeStream.finished(stream, error => {
          note('done', error);
          resolve();
        });
        stream.write('a');
        setTimeout(() => stream.end('b'), 5);
      }),
    'what it does not have': (stream, note) =>
      ['unshift', 'wrap'].forEach(name => {
        try {
          stream[name]();
        } catch (error) {
          note(name, error);
        }
      }),
  };
  Object.keys(uses).forEach(name => {
    it(name, async () => expect((await same(uses[name])).length).to.be.above(1));
    it(`${name}, in small buffers`, () => same(uses[name], {bufSize: 4}));
    it(`${name}, with batch`, () => same(uses[name], {bufSize: 4, batch: true}));
  });

  it('chunks of any size', async () => {
    let seed = 11;
    const random = max => {
      seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
      return (seed >> 8) % max;
    };
    for (let i = 0; i < 60; i++) {
      const steps = Array.from({length: 12}, () => [random(5), random(9)]);
      await same(
        async (stream, note) => {
          if (i % 3 === 0) stream.pipe(slow(note));
          for (const [what, size] of steps) {
            if (what < 3) stream.write(Buffer.alloc(size, 97 + size));
            else if (what === 3) note(stream.read(size));
            else await turns(1);
          }
          stream.end();
          await turns(60);
        },
        {bufSize: 1 + random(10)}
      );
    }
  });

  // both of these were a TypeError
  it('on(data) works', () => {
    const stream = new StreamBuf();
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk.toString()));
    stream.write('a');
    stream.write('b');
    expect(chunks).to.deep.equal(['a', 'b']);
  });
  it('Workbook.xlsx.read takes one', async () => {
    const stream = new StreamBuf();
    stream.write(await fileOf(ws => ws.addRow(['x'])));
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.read(stream);
    expect(workbook.getWorksheet('S').getCell('A1').value).to.equal('x');
  });
});

describe('the streams of others', () => {
  const rowsOf = async input => {
    const rows = [];
    for await (const sheet of new WorkbookReader(input, {})) for await (const row of sheet) rows.push(row.values.slice(1));
    return rows;
  };

  it('WorkbookReader reads one of any package `readable-stream`', async () => {
    const bytes = await fileOf(ws => ws.addRow(['x', 1]));
    const packages = [nodeStream, oldStream, require('jszip/node_modules/readable-stream')];
    for (const {PassThrough, Readable} of packages) {
      const pass = new PassThrough();
      pass.end(bytes);
      const readable = new Readable();
      readable._read = () => {};
      readable.push(bytes);
      readable.push(null);
      for (const input of [pass, readable]) expect(await rowsOf(input)).to.deep.equal([['x', 1]]);
    }
  });

  it('and gives the same error for what is no stream to read', async () => {
    for (const input of [undefined, null, {}, 5, new nodeStream.Writable(), new oldStream.Writable(), new nodeStream.Stream()]) {
      const error = await rowsOf(input).catch(e => e);
      expect(error.message).to.equal(`Could not recognise input: ${input}`);
    }
  });

  [nodeStream, oldStream].forEach((streams, i) => {
    const name = i ? 'readable-stream' : 'node';
    it(`an error in the middle of the file, ${name}`, async () => {
      const bytes = await fileOf(ws => ws.addRow(['x', 1]));
      const input = new streams.PassThrough();
      input.write(bytes.subarray(0, 100));
      setTimeout(() => input.destroy(new Error('mine')), 5);
      expect((await rowsOf(input).catch(e => e)).message).to.equal('mine');
      const again = new streams.PassThrough();
      again.write(bytes.subarray(0, 100));
      setTimeout(() => again.destroy(new Error('mine')), 5);
      expect((await new ExcelJS.Workbook().xlsx.read(again).catch(e => e)).message).to.equal('mine');
    });

    it(`WorkbookWriter waits for a slow destination, ${name}`, async () => {
      let waiting = 0;
      let most = 0;
      const chunks = [];
      const out = new streams.Writable({
        highWaterMark: 1000,
        write(chunk, encoding, callback) {
          most = Math.max(most, ++waiting);
          chunks.push(chunk);
          setTimeout(() => {
            waiting--;
            callback();
          }, 1);
        },
      });
      const events = [];
      ['finish', 'close', 'error'].forEach(event => out.on(event, () => events.push(event)));
      const workbook = new WorkbookWriter({stream: out});
      const sheet = workbook.addWorksheet('S');
      for (let row = 0; row < 3000; row++) {
        if (sheet.addRow([row, `text ${row}`]).commit() === false) await workbook.waitForDrain();
      }
      await workbook.commit();
      expect(most).to.equal(1);
      expect(events[0]).to.equal('finish');
      expect((await rowsOf(nodeStream.Readable.from([Buffer.concat(chunks)]))).length).to.equal(3000);
    });

    it(`an error of the destination is one of commit, ${name}`, async () => {
      const out = new streams.Writable({write: (chunk, encoding, callback) => callback(new Error('mine'))});
      const workbook = new WorkbookWriter({stream: out});
      workbook.addWorksheet('S').addRow([1]).commit();
      expect((await workbook.commit().catch(e => e)).message).to.equal('mine');
    });
  });

  it('a StreamBuf that somebody destroys is an error of commit', async () => {
    for (const error of [undefined, new Error('mine')]) {
      const workbook = new WorkbookWriter({});
      workbook.addWorksheet('S').addRow([1]).commit();
      workbook.stream.destroy(error);
      await pause(5);
      const {message} = await workbook.commit().catch(e => e);
      expect(message).to.equal(error ? 'mine' : 'The output closed before the workbook was complete');
    }
  });
});
