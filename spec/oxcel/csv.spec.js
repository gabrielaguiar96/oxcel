const {PassThrough} = require('stream');

const StreamBuf = verquire('utils/stream-buf');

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
