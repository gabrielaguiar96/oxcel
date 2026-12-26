const {PassThrough, Readable} = require('stream');

const ExcelJS = verquire('exceljs');
const StreamBuf = verquire('utils/stream-buf');

const read = (text, options) => new ExcelJS.Workbook().csv.read(Readable.from([text], {objectMode: false}), options);
const rowsOf = ws => ws.getSheetValues().slice(1).map(row => row.slice(1));

describe('CSV', () => {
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
