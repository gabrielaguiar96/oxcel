// lib/csv has the code of fast-csv 4.3.6 without its packages. It must do the same as the package.
const path = require('path');
const {random} = require('./random-sheet');

const parser = require('../../lib/csv/parser');
const formatter = require('../../lib/csv/formatter');
const {dependencies} = require('../../package.json');

const ROOT = path.dirname(require.resolve('exceljs-original/package.json'));
// eslint-disable-next-line import/no-dynamic-require, node/no-extraneous-require
const original = require(require.resolve('fast-csv', {paths: [ROOT]}));

// all that a stream gives for these writes, and its error
const run = (create, options, writes, events = []) =>
  new Promise(resolve => {
    const all = [];
    const end = error => resolve(JSON.stringify([all, error ? error.message : null], (key, value) => (value === undefined ? 'undefined' : value)));
    try {
      const stream = create(options);
      events.forEach(name => stream.on(name, (...values) => all.push([name, ...values])));
      stream.on('data', data => all.push(Buffer.isBuffer(data) ? data.toString() : data));
      stream.on('error', end).on('end', () => end());
      writes.forEach(one => stream.write(one));
      stream.end();
    } catch (error) {
      end(error);
    }
  });

describe('the code of fast-csv', () => {
  it('needs no other packages', () => {
    expect(Object.keys(dependencies).filter(name => /csv|lodash/.test(name))).to.deep.equal([]);
  });

  it('reads as the package', async function() {
    this.timeout(60000);
    const PIECES = ['a', 'b', '1', '"', '""', ',', ',', ';', '\n', '\n', '\r\n', '\r', ' ', '\t', '#', '\\', 'é', '"x"', '"a,b"', '"a\nb"', '|', 'toString', '\u{1f600}'];
    const seen = {};
    for (let seed = 1; seed <= 3000; seed++) {
      const next = random(seed);
      const pick = list => list[Math.floor(next() * list.length)];
      const maybe = (name, list) => (next() < 0.25 ? {[name]: pick(list)} : {});
      const options = {
        ...maybe('delimiter', [';', '\t', '|', '.', '^', ',,', undefined]),
        ...maybe('quote', ["'", null, '#']),
        ...maybe('escape', ['\\', '"', null]),
        ...maybe('comment', ['#', null, undefined]),
        ...maybe('headers', [true, ['a', 'b'], ['a', undefined, 'c'], ['a', 'a', '1', '1'], names => names.map(name => name.toUpperCase()), []]),
        ...maybe('renameHeaders', [true]),
        ...maybe('strictColumnHandling', [true]),
        ...maybe('discardUnmappedColumns', [true]),
        ...maybe('ignoreEmpty', [true]),
        ...maybe(pick(['trim', 'ltrim', 'rtrim']), [true]),
        ...maybe(pick(['maxRows', 'skipRows', 'skipLines']), [0, 1, 3]),
        ...maybe('objectMode', [false]),
      };
      const text = Array.from({length: Math.floor(next() * 40)}, () => pick(PIECES)).join('');
      const bytes = Buffer.from((next() < 0.1 ? '\ufeff' : '') + text);
      const at = Math.floor(next() * bytes.length);
      const writes = [bytes.slice(0, at), bytes.slice(at)];
      const events = ['headers', 'data-invalid'];
      const expected = await run(original.parse, options, writes, events);
      expect(await run(parser, options, writes, events), `seed ${seed}`).to.equal(expected);
      const [rows, error] = JSON.parse(expected);
      seen[(error && error.slice(0, 22)) || (rows.length ? 'rows' : 'nothing')] = true;
    }
    expect(Object.keys(seen)).to.include.members(['rows', 'nothing', 'Duplicate headers foun', 'Parse Error: missing c', 'Parse Error: expected:', 'Unexpected Error: colu', 'delimiter option must ']);
  });

  it('writes as the package', async function() {
    this.timeout(60000);
    const VALUES = ['a', '', 'a,b', 'x"y', 'a\nb', '|', 'a;b', "it's", 1, 0, -0, NaN, null, undefined, true, 'é\0', new Date(0), {b: 1}, '.', 'a\\b'];
    for (let seed = 1; seed <= 3000; seed++) {
      const next = random(seed);
      const pick = list => list[Math.floor(next() * list.length)];
      const maybe = (name, list) => (next() < 0.25 ? {[name]: pick(list)} : {});
      const options = {
        ...maybe('delimiter', [';', '\t', '|']),
        ...maybe('rowDelimiter', ['\r\n', '|', '.', undefined]),
        ...maybe('quote', ["'", true, false]),
        ...maybe('escape', ['\\', "'", null]),
        ...maybe('quoteColumns', [true, false, [true, false], {a: true, b: false}]),
        ...maybe('quoteHeaders', [true, false, [false, true], {b: true}]),
        ...maybe('headers', [true, true, true, false, ['a', 'b'], ['b'], []]),
        ...maybe('writeHeaders', [true, false, null]),
        ...maybe('alwaysWriteHeaders', [true]),
        ...maybe('includeEndRowDelimiter', [true]),
        ...maybe('writeBOM', [true]),
        ...maybe('transform', [row => row, row => [...row].reverse(), row => (row.length ? null : row), (row, done) => done(null, row), 'no']),
      };
      const kind = next();
      const makeRow = () => {
        const values = Array.from({length: Math.floor(next() * 4)}, () => pick(VALUES));
        if (kind < 0.6) return values;
        if (kind < 0.8) return values.map((value, i) => ['abcd'[i], value]);
        return Object.assign({}, ...values.map((value, i) => ({['abcd'[i]]: value})));
      };
      const rows = Array.from({length: Math.floor(next() * 4)}, makeRow);
      // the same row again: it may be the one of the headers
      if (rows.length && next() < 0.3) rows.push(Array.isArray(rows[0]) ? [...rows[0]] : {...rows[0]}, rows[0]);
      expect(await run(formatter, options, rows), `seed ${seed}`).to.equal(await run(original.format, options, rows));
    }
  });
});
