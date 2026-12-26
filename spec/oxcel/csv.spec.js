const {PassThrough, Readable} = require('stream');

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
