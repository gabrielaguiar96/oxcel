// What the files in dist/ have in place of the modules of Node (scripts/browser-*.js) does the same
const crypto = require('crypto');
const zlib = require('zlib');
const {expect} = require('chai');
const small = require('../../scripts/browser-crypto');
const flate = require('../../scripts/browser-zlib');
const util = require('../../scripts/browser-util');

// {bytes, error} of all that a stream gives
const run = (stream, pieces) =>
  new Promise(resolve => {
    const chunks = [];
    const finish = error => resolve({bytes: Buffer.concat(chunks), error: error && error.message});
    stream.on('data', chunk => chunks.push(chunk));
    stream.on('end', () => finish());
    stream.on('error', finish);
    pieces.forEach(piece => stream.write(piece));
    stream.end();
  });

const cut = (bytes, size) => Array.from({length: Math.ceil(bytes.length / size)}, (_, i) => bytes.slice(i * size, (i + 1) * size));

const DATA = Buffer.from(Array.from({length: 20000}, (_, i) => `<c r="A${i}"><v>${(i * 7919) % 10007}</v></c>`).join(''));

describe('the modules of Node in a browser', () => {
  it('have the hash of a password', () => {
    ['sha1', 'sha256', 'sha384', 'sha512'].forEach(name => {
      for (let size = 0; size < 300; size++) {
        const bytes = Buffer.from(Array.from({length: size}, (_, i) => (i * 31 + size * 7) % 256));
        const good = crypto.createHash(name).update(bytes).digest('hex');
        const half = Math.floor(size / 2);
        const hash = small.createHash(name).update(bytes.slice(0, half)).update(bytes.slice(half));
        expect(hash.digest().toString('hex'), `${name} ${size}`).to.equal(good);
      }
    });
    const long = crypto.randomBytes(300000);
    expect(small.createHash('sha512').update(long).digest().equals(crypto.createHash('sha512').update(long).digest())).to.equal(true);
    expect(() => small.createHash('md5')).to.throw('not supported');
  });

  it('have the AES of a file with a password', () => {
    [16, 24, 32].forEach(size =>
      ['cbc', 'ecb'].forEach(mode => {
        const key = crypto.randomBytes(size);
        const iv = mode === 'cbc' ? crypto.randomBytes(16) : null;
        const name = `aes-${size * 8}-${mode}`;
        const data = crypto.randomBytes(16 * 50);
        ['createCipheriv', 'createDecipheriv'].forEach(way => {
          const [good, our] = [crypto, small].map(from => {
            const cipher = from[way](name, key, iv);
            cipher.setAutoPadding(false);
            return Buffer.concat([cipher.update(data.slice(0, 48)), cipher.update(data.slice(48)), cipher.final()]);
          });
          expect(our.equals(good), `${name} ${way}`).to.equal(true);
        });
      })
    );
  });

  it('pack and unpack a part of a zip', async () => {
    for (const data of [DATA, Buffer.alloc(0), Buffer.from('a'), crypto.randomBytes(70000)]) {
      for (const size of [1000, 1 << 16]) { // eslint-disable-line no-bitwise
        const chunkSize = size;
        const packed = await run(flate.createDeflateRaw({level: 6, chunkSize}), cut(data, size)); // eslint-disable-line no-await-in-loop
        expect(packed.error).to.equal(undefined);
        expect(zlib.inflateRawSync(packed.bytes).equals(data)).to.equal(true);
        const unpacked = await run(flate.createInflateRaw({chunkSize}), cut(zlib.deflateRawSync(data), size)); // eslint-disable-line no-await-in-loop
        expect(unpacked.error).to.equal(undefined);
        expect(unpacked.bytes.equals(data)).to.equal(true);
      }
    }
  });

  it('say what is wrong with a part, and give what came before it', async () => {
    const packed = zlib.deflateRawSync(DATA);
    const broken = Buffer.from(packed);
    broken.fill(255, 20000, 20100);
    for (const bytes of [packed.slice(0, 20000), broken, Buffer.alloc(0), Buffer.from([255, 255, 255])]) {
      const good = await run(zlib.createInflateRaw({chunkSize: 1024}), [bytes]); // eslint-disable-line no-await-in-loop
      const our = await run(flate.createInflateRaw({chunkSize: 1024}), [bytes]); // eslint-disable-line no-await-in-loop
      expect(!!our.error).to.equal(!!good.error);
      const both = Math.min(our.bytes.length, good.bytes.length);
      expect(good.bytes.slice(0, both).equals(our.bytes.slice(0, both))).to.equal(true);
      expect(Math.abs(our.bytes.length - good.bytes.length)).to.be.below(1025);
    }
    // the start of a part, whose end nobody has
    const start = await run(flate.createInflateRaw({chunkSize: 1024, finishFlush: flate.constants.Z_SYNC_FLUSH}), [packed.slice(0, 1024)]);
    expect(start.error).to.equal(undefined);
    expect(start.bytes.length).to.be.above(1024);
    // what comes after the end does not count
    const more = await run(flate.createInflateRaw(), [packed, Buffer.from('more')]);
    expect(more.error).to.equal(undefined);
    expect(more.bytes.equals(DATA)).to.equal(true);
  });

  it('make a promise of a function', async () => {
    expect(await util.promisify((a, b, done) => done(null, a + b))(1, 2)).to.equal(3);
    const error = await util.promisify(done => done(new Error('no')))().catch(e => e);
    expect(error.message).to.equal('no');
  });
});
