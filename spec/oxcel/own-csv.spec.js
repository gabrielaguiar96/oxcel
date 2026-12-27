// lib/csv reads and writes as fast-csv and Day.js do: the same files and options in both, and what is not the same
const {execFileSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {PassThrough, Readable, Writable} = require('stream');
const original = require('./csv-original');
const {random} = require('./random-sheet');

const ExcelJS = verquire('exceljs');
const {dateWriter, datesReader} = verquire('csv/dates');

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
    error = failure.message;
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
});
module.exports = {execFileSync, fs, os, path, PassThrough, Writable, dateWriter, datesReader};
