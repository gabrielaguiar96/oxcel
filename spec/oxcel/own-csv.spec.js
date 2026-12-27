// lib/csv reads and writes as fast-csv and Day.js do: the same files and options in both, and what is not the same
const {execFile} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {Readable, Writable} = require('stream');
const original = require('./csv-original');
const {random} = require('./random-sheet');

const ExcelJS = verquire('exceljs');
const LIB = path.join(__dirname, '../../lib');

// more of them by hand: CSV_CASES=100000 CSV_SEED=5
const CASES = Number(process.env.CSV_CASES || 1500);
const SEED = Number(process.env.CSV_SEED || 1);

const tools = seed => {
  const next = random(seed);
  const int = max => Math.floor(next() * max);
  const pick = list => list[int(list.length)];
  const some = (part, list) => (next() < part ? pick(list) : undefined);
  const cut = bytes => {
    const pieces = [];
    for (let at = 0; at < bytes.length; ) {
      const size = 1 + int(pick([1, 4, 20, 100]));
      pieces.push(bytes.slice(at, at + size));
      at += size;
    }
    return pieces;
  };
  return {int, pick, some, cut, next};
};
// undefined is no option
const given = options => Object.fromEntries(Object.entries(options).filter(([, value]) => value !== undefined));

const resultOf = async (work, workbook, calls) => {
  let error;
  try {
    await work();
  } catch (failure) {
    // each engine has its own words for these, with the names of our variables
    error = failure instanceof TypeError ? 'TypeError' : failure.message;
  }
  const [sheet] = workbook.worksheets;
  return {error, calls, values: sheet.getSheetValues(), headers: (sheet.columns || []).map(column => column && column.key)};
};

const readBoth = (pieces, options) =>
  Promise.all(
    [(workbook, stream, own) => workbook.csv.read(stream, own), original.read].map(read => {
      const workbook = new ExcelJS.Workbook();
      const calls = [];
      const map = (value, index) => {
        calls.push([value, index]);
        return value;
      };
      return resultOf(() => read(workbook, Readable.from(pieces), {map, ...options}), workbook, calls);
    })
  );

const textOf = bytes => bytes.toString('latin1');

describe('CSV without fast-csv and Day.js', () => {
  it('reads what fast-csv reads, cut at any byte and with any options', async () => {
    const {int, pick, some, cut, next} = tools(SEED);
    let rows = 0;
    let errors = 0;
    for (let i = 0; i < CASES; i++) {
      const delimiter = some(0.4, [';', '\t', ' ', '|', 'a', '^', '\\', ']', '\n', '"']);
      const quote = some(0.3, ["'", '"', null, false, '', ' ', 'a', ',', '\n', '""']);
      const escape = some(0.3, ['\\', '"', "'", null, 'a', '', ',']);
      const comment = some(0.3, ['#', '"', 'a', ' ', null, '', ',', '\n']);
      const names = ['a', 'b', '', undefined, 'constructor', '__proto__', null];
      const parserOptions = given({
        delimiter,
        quote,
        escape,
        comment,
        headers: some(0.5, [
          true,
          false,
          null,
          Array.from({length: int(5)}, () => pick(names)),
          row => row.map((name, c) => (c % 2 ? undefined : `${name}${c}`)),
          () => ['x', 'y', 'z'],
          () => undefined,
        ]),
        renameHeaders: some(0.2, [true]),
        ignoreEmpty: some(0.3, [true]),
        strictColumnHandling: some(0.3, [true]),
        discardUnmappedColumns: some(0.4, [true]),
        trim: some(0.2, [true, false]),
        ltrim: some(0.2, [true]),
        rtrim: some(0.2, [true]),
        maxRows: some(0.2, [0, 1, 2, 3, -1]),
        skipLines: some(0.2, [0, 1, 2]),
        skipRows: some(0.2, [0, 1, 2]),
        encoding: some(0.2, ['utf8', 'latin1', 'utf16le']),
      });
      const signs = [delimiter || ',', delimiter || ',', quote || '"', quote || '"', escape || '"', comment || '#'];
      const letters = ['\n', '\n', '\r\n', '\r', ' ', '\t', 'a', 'é', '😀', '\u00a0', '12', 'text', '\ufeff', '\u2028', '0'];
      const length = int(pick([3, 12, 60]));
      let text = next() < 0.1 ? '\ufeff' : '';
      // some are nearly good, so that they have more than an error
      if (next() < 0.5) {
        const field = () => {
          const value = Array.from({length: int(4)}, () => pick(letters)).join('');
          return next() < 0.4 && quote !== null && quote !== false ? `${quote || '"'}${value}${quote || '"'}` : value.replace(/[\r\n]/g, '');
        };
        const end = pick(['\n', '\r\n', '\r']);
        for (let r = 0; r < length / 4; r++) text += Array.from({length: 1 + int(4)}, field).join(delimiter || ',') + end;
        if (next() < 0.3) text = text.slice(0, -1);
      } else for (let c = 0; c < length; c++) text += pick(next() < 0.5 ? signs : letters);

      const pieces = cut(Buffer.from(text, parserOptions.encoding));
      const [actual, expected] = await readBoth(pieces, {parserOptions});
      const about = JSON.stringify({i, parserOptions, headers: `${parserOptions.headers}`, pieces: pieces.map(textOf)});
      expect(actual, about).to.deep.equal(expected);
      rows += expected.values.length;
      errors += expected.error ? 1 : 0;
    }
    expect(rows).to.be.above(CASES);
    expect(errors).to.be.above(CASES / 20);
  }).timeout(300000);

  it('writes what fast-csv writes, with any options', async () => {
    const {int, pick, some, next} = tools(SEED + 1);
    let errors = 0;
    for (let i = 0; i < CASES; i++) {
      const delimiter = some(0.4, [';', '\t', '|', '||', 'a', '^', '\\', ']', '-', '', '1']);
      const quote = some(0.3, ["'", '"', true, false, '', '.', '$', '|', 'a', "''"]);
      const flags = () => some(0.4, [true, false, [true, false, true], {a: true, constructor: true, 1: true}]);
      const formatterOptions = given({
        delimiter,
        quote,
        escape: some(0.3, ['\\', '"', "'", '$', '$&', true, null, '']),
        rowDelimiter: some(0.3, ['\r\n', '\r', '\n\n', '.', '']),
        quoteColumns: flags(),
        quoteHeaders: flags(),
        headers: some(0.5, [true, false, null, [], ['a', 'b'], ['a', 'x"y', 'z,', 'w'], [undefined, 'constructor']]),
        writeHeaders: some(0.3, [true, false, null]),
        includeEndRowDelimiter: some(0.3, [true]),
        writeBOM: some(0.3, [true]),
        alwaysWriteHeaders: some(0.3, [true]),
        transform: some(0.4, [
          row => row.slice().reverse(),
          row => (row.length % 2 ? null : row),
          row => ({a: row[0], b: row[1], constructor: 'c'}),
          row => row.map((value, c) => [`n${c}`, value]),
          _row => 'text',
          (row, callback) => callback(null, [...row, 'x']),
          (row, callback) => setImmediate(callback, null, row.concat('later')),
          (row, callback) => (row.length > 3 ? callback(new Error('too long')) : callback(null, row)),
          _row => {
            throw new Error('no such row');
          },
          7,
        ]),
      });
      const values = ['a', 'b,c', 'x"y', "it's", '', ' ', 'l\nm', 'r\rn', 'n\0u', 'p|q', '$&', 'c.d', 'é', '😀', '\ud83d', 0, -1.5, 1e21, true, null, undefined];
      const others = [new Date(int(2e12)), {formula: 'A1', result: 3}, {error: '#N/A'}, {text: 't', hyperlink: 'http://h'}, {richText: [{text: 'r'}]}];
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('a');
      for (let r = int(6); r > 0; r--) {
        const row = [];
        for (let c = int(5); c >= 0; c--) if (next() < 0.8) row[c] = next() < 0.8 ? pick(values) : pick(others);
        sheet.getRow(sheet.rowCount + 1 + int(1.3 * 2)).values = row;
      }
      const options = given({
        formatterOptions,
        encoding: some(0.2, ['utf8', 'latin1', 'utf16le', 'ascii', 'gbk']),
        includeEmptyRows: some(0.3, [true, false]),
        dateUTC: some(0.3, [true]),
        dateFormat: some(0.3, ['DD/MM/YYYY', 'MMMM D, YYYY h:mm A']),
        map: some(0.1, [(value, index) => [index, value], value => value && String(value).toUpperCase()]),
      });
      const [actual, expected] = await Promise.all(
        [workbook.csv.writeBuffer(options), original.write(workbook, options)].map(result => result.then(textOf, error => `error: ${error.message}`))
      );
      expect(actual, JSON.stringify({i, options, transform: `${formatterOptions.transform}`, values: sheet.getSheetValues()})).to.equal(expected);
      errors += expected.startsWith('error') ? 1 : 0;
    }
    expect(errors).to.be.above(CASES / 50);
    expect(errors).to.be.below(CASES / 2);
  }).timeout(300000);

  const run = (child, args, env) =>
    new Promise((resolve, reject) => {
      const options = {env: {...process.env, ...env}};
      execFile(process.execPath, [path.join(__dirname, '../utils', child), ...args], options, (error, stdout) => {
        if (error) reject(error);
        else resolve(JSON.parse(stdout));
      });
    });

  // half an hour of summer time, a day that was not there, zones with seconds, none
  ['UTC', 'America/Sao_Paulo', 'America/New_York', 'Australia/Lord_Howe', 'Pacific/Apia', 'Africa/Monrovia'].forEach((TZ, i) => {
    it(`writes and reads the dates of Day.js in ${TZ}`, async () => {
      const cases = Math.ceil(CASES * 2);
      const {same, dates, different} = await run('csv-dates-child.js', [path.join(LIB, 'csv/dates.js'), SEED + i, cases], {TZ});
      expect(different).to.deep.equal([]);
      expect(same).to.equal(cases * 3);
      expect(dates).to.be.above(cases / 10);
    }).timeout(120000);
  });

  it('needs none of them', async () => {
    const result = await run('csv-alone-child.js', [path.join(LIB, 'exceljs.nodejs.js')], {TZ: 'UTC'});
    expect(result).to.deep.equal({text: 'a,b;\n1,2 Jan 2024', files: []});
  });

  // csv-original.js has these corrections too
  describe('corrects', () => {
    const read = async (pieces, parserOptions, options) => {
      const sheet = await new ExcelJS.Workbook().csv.read(Readable.from(pieces.map(piece => Buffer.from(piece))), {parserOptions, ...options});
      return sheet.getSheetValues().slice(1).map(row => row.slice(1));
    };
    const write = async (rows, formatterOptions) => {
      const workbook = new ExcelJS.Workbook();
      workbook.addWorksheet('a').addRows(rows);
      return (await workbook.csv.writeBuffer({formatterOptions})).toString();
    };

    it('a \\r\\n after a comment that is cut in the middle: it is one end of a line', async () => {
      expect(await read(['#c\r', '\na\r\nb'], {comment: '#'})).to.deep.equal([['a'], ['b']]);
    });

    it('a byte order mark in the middle of the file: it is a letter', async () => {
      const map = value => value;
      expect(await read(['\ufeffa\n', '\ufeffb\n'], {}, {map})).to.deep.equal([['a'], ['\ufeffb']]);
    });

    it('columns with the same empty name: each has its values', async () => {
      expect(await read(['1,2,3\n'], {headers: ['a', '', '']})).to.deep.equal([['a', '', ''], [1, 2, 3]]);
    });

    it('an option that is undefined: it is not there', async () => {
      expect(await read(['a,"b"\n'], {delimiter: undefined, quote: undefined, encoding: undefined})).to.deep.equal([['a', 'b']]);
      expect(await write([['a,b', 1]], {delimiter: undefined, quote: undefined, rowDelimiter: undefined})).to.equal('"a,b",1');
    });

    it('a quote or a delimiter that means something in a regular expression', async () => {
      expect(await write([['a.b', 'c']], {quote: '.'})).to.equal('.a..b.,c');
      expect(await write([['a$b', 'c']], {quote: '$'})).to.equal('$a$$b$,c');
      expect(await write([['a\\b', 'c']], {delimiter: '\\'})).to.equal('"a\\b"\\c');
    });

    it('`objectMode: false`, that lost the rows or was an error: it changes nothing', async () => {
      expect(await read(['a,b\n1,2\n'], {objectMode: false})).to.deep.equal([['a', 'b'], [1, 2]]);
      expect(await write([['a', 1]], {objectMode: false})).to.equal('a,1');
    });

    it('the message about a quote that never ends: it does not have the whole file', async () => {
      const error = await read(['a\n"', 'some text '.repeat(1e6)]).catch(e => e);
      expect(error.message).to.match(/^Parse Error: missing closing: '"' in line: at '"some text /);
      expect(error.message.length).to.be.below(11000);
    });
  });

  describe('streams', () => {
    const bookOf = rows => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('a');
      for (let i = 0; i < rows; i++) sheet.addRow([`some text ${i}`, i]);
      return workbook;
    };
    const folder = () => fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-own-csv-'));

    it('wait for a slow destination, and what changes after the call is not in the file', async () => {
      const workbook = bookOf(20000);
      const expected = await workbook.csv.writeBuffer();
      const pieces = [];
      let waiting = 0;
      const slow = new Writable({
        highWaterMark: 1024,
        write(piece, _, callback) {
          pieces.push(piece);
          waiting = Math.max(waiting, slow.writableLength);
          setTimeout(callback, 1);
        },
      });
      const end = workbook.csv.write(slow);
      workbook.getWorksheet('a').getCell('A20000').value = 'too late';
      await end;
      expect(Buffer.concat(pieces).equals(expected)).to.equal(true);
      expect(pieces.length).to.be.above(5);
      // two pieces of 64 KB
      expect(waiting).to.be.below(140000);
    });

    it('do not take the whole source at once', async () => {
      let sent = 0;
      let used = 0;
      let most = 0;
      const piece = Buffer.from('a,b\n'.repeat(1000));
      const source = new Readable({
        highWaterMark: 1,
        read() {
          sent++;
          most = Math.max(most, sent - used / 1000);
          setImmediate(() => this.push(sent > 60 ? null : piece));
        },
      });
      const map = (value, index) => {
        used += index ? 0 : 1;
        return value;
      };
      const sheet = await new ExcelJS.Workbook().csv.read(source, {map});
      expect(sheet.rowCount).to.equal(60000);
      expect(most).to.be.below(25);
    });

    it('that are texts can be read too', async () => {
      const sheet = await new ExcelJS.Workbook().csv.read(Readable.from(['a,"é', '1"\r', '\nb']));
      expect(sheet.getSheetValues().slice(1).map(row => row.slice(1))).to.deep.equal([['a', 'é1'], ['b']]);
    });

    it('a file that cannot be read or written is an error of the promise', async () => {
      const dir = folder();
      const errors = await Promise.all(
        [
          bookOf(1).csv.writeFile(path.join(dir, 'none/a.csv')),
          bookOf(1).csv.writeFile(dir),
          new ExcelJS.Workbook().csv.readFile(dir),
          new ExcelJS.Workbook().csv.readFile(path.join(dir, 'a.csv')),
        ].map(promise => promise.then(() => 'no error', error => error.code || error.message))
      );
      expect(errors.slice(0, 3)).to.deep.equal(['ENOENT', 'EISDIR', 'EISDIR']);
      expect(errors[3]).to.match(/^File not found/);
    });

    it('an error of a `transform` that answers later is an error of all the ways to write', async () => {
      const formatterOptions = {transform: (row, callback) => setImmediate(callback, new Error('no such row'))};
      const errors = await Promise.all(
        [
          bookOf(3).csv.writeBuffer({formatterOptions}),
          bookOf(3).csv.writeFile(path.join(folder(), 'a.csv'), {formatterOptions}),
          bookOf(3).csv.write(new Writable({write: (piece, _, callback) => callback()}), {formatterOptions}),
        ].map(promise => promise.catch(error => error.message))
      );
      expect(errors).to.deep.equal(['no such row', 'no such row', 'no such row']);
    });
  });
});
