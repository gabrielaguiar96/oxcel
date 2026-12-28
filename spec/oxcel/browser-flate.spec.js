// A browser packs and unpacks the parts of a zip itself, if it can. Node has the same functions
const zlib = require('zlib');
const {expect} = require('chai');

const PATH = require.resolve('../../lib/utils/flate');
const NAMES = ['CompressionStream', 'DecompressionStream'];
const DATA = Buffer.from(Array.from({length: 20000}, (_, i) => `<c r="A${i}"><v>${i * 7}</v></c>`).join(''));

const canPack = () => {
  try {
    return !!NAMES.map(name => new global[name]('deflate-raw'));
  } catch (error) {
    return false;
  }
};

// `flate` as a browser with these classes has it
const inBrowser = async (classes, work) => {
  const old = NAMES.map(name => global[name]);
  const {[PATH]: loaded} = require.cache;
  delete require.cache[PATH];
  process.browser = true;
  NAMES.forEach(name => { global[name] = classes[name]; });
  try {
    return await work(require('../../lib/utils/flate'));
  } finally {
    delete process.browser;
    NAMES.forEach((name, i) => { global[name] = old[i]; });
    require.cache[PATH] = loaded;
  }
};

// classes that say how often somebody uses them
const counting = () => {
  const count = {};
  const classes = {};
  NAMES.forEach(name => {
    count[name] = 0;
    const Native = global[name];
    classes[name] = function(format) {
      count[name]++;
      return new Native(format);
    };
  });
  return {count, classes};
};

describe('the zip of a browser', () => {
  before(function() {
    if (!canPack()) this.skip();
  });

  it('comes from the browser itself with the usual level', async () => {
    const {count, classes} = counting();
    await inBrowser(classes, async ({deflate, inflate}) => {
      for (const level of [-1, 6]) {
        const packed = await deflate(DATA, level);
        expect(packed).to.be.instanceOf(Buffer);
        expect(zlib.inflateRawSync(packed).equals(DATA)).to.equal(true);
        expect((await inflate(packed, DATA.length)).equals(DATA)).to.equal(true);
      }
    });
    expect(count).to.deep.equal({CompressionStream: 2, DecompressionStream: 2});
  });

  it('is as before with another level, and for a small part', async () => {
    const {count, classes} = counting();
    await inBrowser(classes, async ({deflate, inflate}) => {
      expect(zlib.inflateRawSync(await deflate(DATA, 1)).equals(DATA)).to.equal(true);
      const small = DATA.slice(0, 1000);
      expect((await inflate(await deflate(small, -1), 1000)).equals(small)).to.equal(true);
    });
    expect(count).to.deep.equal({CompressionStream: 0, DecompressionStream: 0});
  });

  it('is as before in a browser that has nothing for it, or not for a zip', async () => {
    const no = function(format) { throw new TypeError(`Unsupported format: ${format}`); };
    for (const classes of [{}, {CompressionStream: no, DecompressionStream: no}]) {
      await inBrowser(classes, async ({deflate, inflate}) => {
        const packed = await deflate(DATA, -1);
        expect((await inflate(packed, DATA.length)).equals(DATA)).to.equal(true);
      });
    }
  });

  it('gives no more than the size that the zip says, and nothing that is broken', async () => {
    await inBrowser(counting().classes, async ({deflate, inflate}) => {
      const packed = await deflate(DATA, -1);
      expect(await inflate(packed, 20000)).to.equal(undefined);
      expect(await inflate(packed, DATA.length + 1)).to.equal(undefined);
      expect(await inflate(packed.slice(0, packed.length >> 1), DATA.length)).to.equal(undefined); // eslint-disable-line no-bitwise
      // JSZip reads a file that has something after its end
      const longer = Buffer.concat([packed, Buffer.from('more')]);
      expect((await inflate(longer, DATA.length)).equals(DATA)).to.equal(true);
    });
  });

  it('packs a file in pieces, with its crc', async () => {
    const pieces = [DATA.slice(0, 7), DATA.slice(7, 90000), DATA.slice(90000)];
    const crc = require('../../lib/utils/crc32')(DATA);
    const {classes} = counting();
    for (const [some, level] of [[classes, 6], [classes, 1], [{}, 6]]) {
      await inBrowser(some, async ({pack}) => {
        const packed = await pack(pieces, level);
        expect([packed.crc, packed.size]).to.deep.equal([crc, DATA.length]);
        expect(zlib.inflateRawSync(Buffer.concat(packed.data)).equals(DATA)).to.equal(true);
      });
    }
  });
});
