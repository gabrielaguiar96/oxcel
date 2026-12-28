const fs = require('fs');
const os = require('os');
const path = require('path');
const {PassThrough, Readable} = require('stream');
const dayjs = require('dayjs').extend(require('dayjs/plugin/customParseFormat'));
const {random} = require('./random-sheet');

const ExcelJS = verquire('exceljs');
const StreamBuf = verquire('utils/stream-buf');

const read = (text, options) => new ExcelJS.Workbook().csv.read(Readable.from([text], {objectMode: false}), options);
const rowsOf = ws => ws.getSheetValues().slice(1).map(row => row.slice(1));

describe('CSV', () => {
  describe('reading with headers', () => {
    const TEXT = 'name,total\nAna,2\nJoão,3.5\n';
    const EXPECTED = [['name', 'total'], ['Ana', 2], ['João', 3.5]];

    it('from the first row', async () => {
      const ws = await read(TEXT, {parserOptions: {headers: true}});
      expect(rowsOf(ws)).to.deep.equal(EXPECTED);
      expect(ws.getColumn('total').number).to.equal(2);
      expect(ws.getRow(3).getCell('total').value).to.equal(3.5);
    });

    it('of a file with nothing else', async () => {
      expect(rowsOf(await read('name,total\n', {parserOptions: {headers: true}}))).to.deep.equal([['name', 'total']]);
    });

    it('from an array, for a file without them or in the place of its own', async () => {
      const headers = ['name', 'total'];
      expect(rowsOf(await read(TEXT.replace(/.*\n/, ''), {parserOptions: {headers}}))).to.deep.equal(EXPECTED);
      const parserOptions = {headers: ['x', 'y'], renameHeaders: true};
      expect(rowsOf(await read(TEXT, {parserOptions}))).to.deep.equal([['x', 'y'], ...EXPECTED.slice(1)]);
    });

    it('from a function, that can leave out a column', async () => {
      const seen = [];
      const map = (value, index) => {
        seen.push([value, index]);
        return value;
      };
      const parserOptions = {headers: names => names.map(name => (name === 'b' ? undefined : name.toUpperCase()))};
      expect(rowsOf(await read('a,b,c\n1,2,3\n', {map, parserOptions}))).to.deep.equal([['A', 'C'], ['1', '3']]);
      expect(seen).to.deep.equal([['1', 0], ['3', 2]]);
    });

    it('that are the names of properties of an object', async () => {
      const ws = await read('constructor,toString\n1,2\n', {parserOptions: {headers: true}});
      expect(rowsOf(ws)).to.deep.equal([['constructor', 'toString'], [1, 2]]);
    });

    it('that are there twice: an error', async () => {
      const error = await read('a,a\n1,2\n', {parserOptions: {headers: true}}).catch(e => e);
      expect(error.message).to.match(/Duplicate headers/);
    });
  });

  it('an error in `map` is an error of the promise', async () => {
    const map = () => {
      throw new Error('no such client');
    };
    expect((await read('a\n', {map}).catch(e => e)).message).to.equal('no such client');
  });

  it('texts that only look like something else', async () => {
    const ws = await read('a;    ;\t;b; 12 ;0;"\n";constructor;toString\n', {parserOptions: {delimiter: ';'}});
    expect(rowsOf(ws)).to.deep.equal([['a', '    ', '\t', 'b', 12, 0, '\n', 'constructor', 'toString']]);
  });

  describe('dates', () => {
    const DEFAULTS = ['YYYY-MM-DD[T]HH:mm:ssZ', 'YYYY-MM-DD[T]HH:mm:ss', 'MM-DD-YYYY', 'YYYY-MM-DD'];
    // all the formats, for each text: what this did before
    const slow = (text, formats) => {
      for (const format of formats) {
        const date = dayjs(text, format, true);
        if (date.isValid()) return new Date(date.valueOf());
      }
      return text;
    };
    const FORMATS = [
      DEFAULTS,
      ['DD/MM/YYYY', 'D/M/YY'],
      ['YYYY-MM-DD HH:mm:ss.SSS', 'H:m:s D.M.YYYY'],
      ['MMM D, YYYY', 'MMMM D YYYY h:mm A', 'dddd'],
      ['[on] YYYY-MM-DD', '[YYYY] DD', '(DD+MM)', 'YYYYMMDD[x]', 'YYYY-MM-DDTHH:mm'],
      ['ZZ YYYY', 'YYYY-MM-DD[T]HH:mm:ssZZ'],
    ];

    it('are the same as when each text goes to dayjs', async () => {
      const r = random(7);
      const int = max => Math.floor(r() * max);
      const texts = [];
      for (let i = 0; i < 1500; i++) {
        const formats = FORMATS[int(FORMATS.length)];
        let text = dayjs(new Date(int(4e12) - 1e12)).format(formats[int(formats.length)]);
        // most of them get something wrong
        const at = int(text.length + 1);
        if (r() < 0.6) text = text.slice(0, at) + '0123456789-/: TZ+aM'[int(19)] + text.slice(at + int(2));
        texts.push(text);
      }
      texts.push('2024-02-30', '2024-13-01', '2024-01-02T03:04:05Z', '2024-01-02T03:04:05+03:00', '2024-01-02T03:04:05-0300', 'Invalid Date', '٢٠٢٤-٠١-٠٢', '02-30-2024', 'x', '2024-1-2');
      const list = texts.filter(text => Number.isNaN(Number(text)) && !/["\n]/.test(text));
      for (const formats of FORMATS) {
        const ws = await read(list.map(text => `"${text}"`).join('\n'), formats === DEFAULTS ? {} : {dateFormats: formats});
        const values = rowsOf(ws).map(([value]) => value);
        list.forEach((text, i) => expect(values[i], `${text} with ${formats}`).to.deep.equal(slow(text, formats)));
      }
    });

    it('cost nothing for the other texts', async () => {
      const text = Array.from({length: 5000}, (_, i) => `name ${i},some text,abc,2024-x,done,12-ab`).join('\n');
      const start = Date.now();
      const ws = await read(text);
      expect(ws.rowCount).to.equal(5000);
      // it was 25 times as much
      expect(Date.now() - start).to.be.below(1000);
    });
  });

  describe('encoding', () => {
    const book = () => {
      const wb = new ExcelJS.Workbook();
      wb.addWorksheet('a').addRows([['ção', 'é'], ['ü', 1]]);
      return wb;
    };
    const TEXT = 'ção,é\nü,1';

    ['latin1', 'utf16le', 'utf8', undefined].forEach(encoding => {
      it(`${encoding} in writeBuffer, writeFile and write`, async () => {
        const expected = Buffer.from(TEXT, encoding);
        const options = encoding && {encoding};
        expect((await book().csv.writeBuffer(options)).equals(expected)).to.equal(true);

        const filename = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-csv-')), 'a.csv');
        await book().csv.writeFile(filename, options);
        expect(fs.readFileSync(filename).equals(expected)).to.equal(true);

        const chunks = [];
        const stream = new PassThrough();
        stream.on('data', chunk => chunks.push(chunk));
        await book().csv.write(stream, options);
        expect(Buffer.concat(chunks).equals(expected)).to.equal(true);
      });
    });

    it('with a byte order mark', async () => {
      const buffer = await book().csv.writeBuffer({encoding: 'utf16le', formatterOptions: {writeBOM: true}});
      expect(buffer.equals(Buffer.from(`\ufeff${TEXT}`, 'utf16le'))).to.equal(true);
    });

    ['gbk', 'base64', 'hex'].forEach(encoding => {
      it(`${encoding}, not one for a text file: UTF-8, as before`, async () => {
        expect((await book().csv.writeBuffer({encoding})).toString()).to.equal(TEXT);
      });
    });
  });
});

describe('StreamBuf', () => {
  it('pipe gives the destination, as any stream', async () => {
    const stream = new StreamBuf();
    const chunks = [];
    const last = stream.pipe(new PassThrough()).pipe(new PassThrough());
    last.on('data', chunk => chunks.push(chunk));
    const end = new Promise(resolve => last.on('end', resolve));
    stream.write('hello');
    stream.end();
    await end;
    expect(Buffer.concat(chunks).toString()).to.equal('hello');
  });
});
