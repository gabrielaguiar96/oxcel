// zip-reader.js and zip-builder.js next to JSZip, whose place they have: what opens, the messages, all the options
// and the bytes of the headers
/* global Blob, Bun */
const {Readable, PassThrough} = require('stream');
const vm = require('vm');
const zlib = require('zlib');
const JSZip = require('jszip');
const JSZipEntries = require('jszip/lib/zipEntries');
const JSZipObject = require('jszip/lib/object');
const {rawZip, extraField, unicodePath, fields} = require('./raw-zip');

const ZipReader = verquire('utils/zip-reader');
const ZipBuilder = verquire('utils/zip-builder');
const ExcelJS = verquire('exceljs');
const engines = verquire('engine');

// The faults of JSZip that zip-reader.js does not have, put right there too. Each has a test below
const {readBlockZip64EndOfCentral} = JSZipEntries.prototype;
const {file: fileOfJSZip} = JSZipObject;
const correct = () => {
  // the data after the numbers of zip64: it never gets to the end of them, and with a negative length it never stops
  JSZipEntries.prototype.readBlockZip64EndOfCentral = function() {
    const {reader} = this;
    const size = reader.readInt(8);
    const {readInt} = reader;
    let isFirst = true;
    reader.index -= 8;
    reader.readInt = function(bytes) {
      const value = readInt.call(this, bytes);
      if (!isFirst) return value;
      isFirst = false;
      return 44;
    };
    try {
      readBlockZip64EndOfCentral.call(this);
    } finally {
      delete reader.readInt;
    }
    this.zip64EndOfCentralSize = size;
  };
  // a folder that only its Unix attributes say is a file for `load`, and then it is not there
  JSZipObject.file = function(...args) {
    const result = fileOfJSZip.apply(this, args);
    return args.length === 1 && result === null ? {} : result;
  };
};
const restore = () => {
  JSZipEntries.prototype.readBlockZip64EndOfCentral = readBlockZip64EndOfCentral;
  JSZipObject.file = fileOfJSZip;
};

// all that a user can see of a zip
const look = async (load, data) => {
  let files;
  try {
    ({files} = await load(data));
  } catch (error) {
    return {error: error.message};
  }
  const list = [];
  for (const entry of Object.values(files)) {
    let content;
    try {
      content = (await entry.async('nodebuffer')).toString('latin1');
      const text = await entry.async('string');
      if (text !== Buffer.from(content, 'latin1').toString()) throw new Error('another text');
    } catch (error) {
      content = {error: error.message};
    }
    list.push({name: entry.name, dir: entry.dir, content});
  }
  return {list};
};
const both = async (data, copy = data) => {
  const ours = await look(ZipReader.load, data);
  expect(ours).to.deep.equal(await look(JSZip.loadAsync, copy));
  return ours;
};

const LONG = 'some text, again and again. '.repeat(3000);
const FILES = [{name: 'a.txt', data: 'hello'}, {name: 'b/c.txt', data: LONG}];

describe('zip-reader.js reads as JSZip', () => {
  before(correct);
  after(restore);

  const opens = {
    'a usual zip': rawZip(FILES),
    'no files': rawZip([]),
    'bytes before it': rawZip(FILES, {before: 'MZ a program'}),
    'bytes after it': rawZip(FILES, {after: 'and more'}),
    'bytes before the directory': rawZip(FILES, {between: 'hm'}),
    'a comment': rawZip(FILES, {comment: 'about é'}),
    zip64: rawZip(FILES, {big: true}),
    'zip64 and bytes before it': rawZip(FILES, {big: true, before: 'x'}),
    'zip64 for one file': rawZip([{...FILES[0], big: true}, FILES[1]]),
    'sizes after the content': rawZip(FILES.map(file => ({...file, isLate: true}))),
    'stored, with the sizes after it': rawZip(FILES.map(file => ({...file, method: 0, isLate: true}))),
    'a wrong crc': rawZip([{...FILES[0], crc: 5}]),
    'a name of the system': rawZip([{...FILES[0], flags: 0, name: Buffer.from('caf\x82.txt', 'latin1')}]),
    'a UTF-8 name without the flag': rawZip([{...FILES[0], flags: 0, name: 'café.txt'}]),
    'a UTF-8 name with it': rawZip([{...FILES[0], name: 'café 日本 😀.txt'}]),
    'a name in a field': rawZip([{...FILES[0], flags: 0, name: 'caf_.txt', extra: unicodePath(Buffer.from('caf_.txt'), 'café.txt')}]),
    'a field of an old name': rawZip([{...FILES[0], flags: 0, extra: unicodePath(Buffer.from('other'), 'café.txt')}]),
    'a field of another version': rawZip([{...FILES[0], flags: 0, extra: extraField(0x7075, Buffer.from('\x02\0\0\0\0x'))}]),
    'a name in a field and the flag': rawZip([{...FILES[0], extra: unicodePath(Buffer.from('a.txt'), 'b.txt')}]),
    'other fields': rawZip([{...FILES[0], extra: extraField(0x5455, Buffer.from('12345')), localExtra: extraField(9, Buffer.from('x'))}]),
    'a cut field': rawZip([{...FILES[0], extra: Buffer.from([1, 9, 1])}]),
    'another name before the file': rawZip([{...FILES[0], localName: 'z.txt'}]),
    'two files with one name': rawZip([{name: 'x', data: '1'}, FILES[0], {name: 'x', data: 'two'}]),
    'the same bytes for two files': rawZip([FILES[0], {...FILES[0], place: 0}]),
    folders: rawZip([{name: 'a/', method: 0}, {name: 'a/b', method: 0, attributes: 0x10}, {name: 'a/b/c', data: 'x'}]),
    'a folder with content': rawZip([{name: 'a/', data: 'x'}]),
    'a folder of Unix': rawZip([{name: 'a/', method: 0, madeBy: 0x314, attributes: 0x41ed0010}]),
    'odd names': rawZip(['/a', './b', '../c', 'd/../e', 'f//g', 'h/./i', '', '..', 'x\\y', '__proto__', 'toString', '7'].map(name => ({name, data: name}))),
    'an empty file': rawZip([{name: 'a'}, {name: 'b', method: 0}]),
    'a size of 0 and content': rawZip([{name: 'a', data: 'hello', size: 0}]),
    'a size that is too small': rawZip([{...FILES[1], size: 5}]),
    'a size that is too big': rawZip([{...FILES[1], size: 1e6}]),
    'a size that no deflate can have': rawZip([{...FILES[0], size: 2e9}]),
    'a size with a sign': rawZip([{...FILES[0], size: 0x80000001}]),
    'stored, with another size': rawZip([{...FILES[0], method: 0, size: 3}]),
    'content that is no deflate': rawZip([{name: 'a', content: Buffer.from('\xff\xff\xff', 'latin1'), size: 9}, FILES[0]]),
    'cut content': rawZip([{...FILES[1], content: zlib.deflateRawSync(Buffer.from(LONG)).subarray(0, 60)}]),
    'more after the content': rawZip([{...FILES[1], content: Buffer.concat([zlib.deflateRawSync(Buffer.from(LONG)), Buffer.from('more')])}]),
    'fewer files than it says': rawZip(FILES, {end: {count: 7}}),
    'more files than it says': rawZip(FILES, {end: {count: 1}}),
    'an end that says no files': rawZip([], {end: {count: 0}}),
  };
  // without an end, and as long as some chunks of JSZip
  [1, 2].forEach(count => {
    const data = Buffer.from(LONG.slice(0, count << 14));
    const content = zlib.deflateRawSync(data, {finishFlush: zlib.constants.Z_SYNC_FLUSH});
    opens[`${count} chunks and then an error`] = rawZip([{name: 'a', data, content: Buffer.concat([content, Buffer.from([7, 255, 255])])}]);
    opens[`${count} chunks without an end`] = rawZip([{name: 'a', data, content}]);
  });
  Object.keys(opens).forEach(name =>
    it(name, async () => {
      const {error} = await both(opens[name]);
      expect(error).to.equal(undefined);
    })
  );

  const fails = {
    'a comment that has the sign of the end': rawZip(FILES, {comment: 'PK\x05\x06'}),
    nothing: Buffer.alloc(0),
    'some bytes': Buffer.from('hello, world'),
    'a zip without its end': rawZip(FILES).subarray(0, -30),
    'a cut comment': rawZip(FILES, {comment: 'about'}).subarray(0, -2),
    'a password': rawZip([{...FILES[0], flags: 1}]),
    'another method': rawZip([{...FILES[0], method: 14, content: Buffer.from('x')}]),
    'many disks': rawZip(FILES, {big: true, end: {disks: 3}}),
    'a directory that is not there': rawZip(FILES, {end: {size: 1, offset: 0, count: 2}}),
    'bytes that are missing': rawZip(FILES, {end: {offset: 5e6}}),
    'a file that is not where it should be': rawZip([{...FILES[0], place: 3}]),
    'a file after the end': rawZip([{...FILES[0], place: 1e6}]),
    'zip64 without its numbers': Buffer.from(rawZip(FILES, {big: true}).toString('latin1').replace('PK\x06\x07', 'PK\x06\x01'), 'latin1'),
    'zip64 without its end': Buffer.from(rawZip(FILES, {big: true}).toString('latin1').replace('PK\x06\x06', 'PK\x06\x01'), 'latin1'),
    'content that is not there': rawZip([{...FILES[0], packed: 1e6}]),
    'no sizes': rawZip([{...FILES[0], packed: 0xffffffff}]),
    'a short field of a name': rawZip([{...FILES[0], flags: 0, extra: extraField(0x7075, Buffer.from('\x01'))}]),
  };
  Object.keys(fails).forEach(name =>
    it(`not ${name}, and why`, async () => {
      const {error} = await both(fails[name]);
      expect(error).to.be.a('string');
    })
  );

  it('a zip that is cut at any byte', async () => {
    const zip = rawZip([FILES[0], {name: 'b', data: 'x', extra: extraField(9, Buffer.from('12'))}], {comment: 'hi', big: true});
    for (let i = 0; i < zip.length; i++) await both(zip.subarray(0, i));
  });

  it('what has bytes', async () => {
    const zip = rawZip(FILES);
    const exact = zip.buffer.slice(zip.byteOffset, zip.byteOffset + zip.length);
    const other = vm.runInNewContext('list => [new Uint8Array(list), new Uint8Array(list).buffer]')(Array.from(zip));
    const all = [zip, new Uint8Array(zip), exact, zip.toString('latin1'), Array.from(zip), Promise.resolve(zip), Promise.resolve(exact), ...other];
    if (typeof Blob !== 'undefined') all.push(new Blob([zip]), Promise.resolve(new Blob([zip])));
    for (const data of all) expect((await both(data)).list.length).to.equal(2);
  });

  it('and what has none', async () => {
    const all = [undefined, null, 5, {}, true, new Date(0), new Uint16Array(9), new DataView(new ArrayBuffer(9)), Promise.reject(new Error('mine')), Readable.from([Buffer.from('x')]), ''];
    for (const data of all) {
      if (data instanceof Promise) data.catch(() => {});
      expect((await both(data)).error).to.be.a('string');
    }
  });

  it('files that chance made', async function() {
    this.timeout(60000);
    // the same numbers each time
    let seed = 20261227;
    const random = max => {
      seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
      return (seed >> 8) % max;
    };
    const starts = Object.values(opens).filter(({length}) => length < 3000);
    let count = 0;
    for (let i = 0; i < 6000; i++) {
      let bytes = Buffer.from(starts[random(starts.length)]);
      const at = random(bytes.length);
      switch (random(6)) {
        case 0:
          bytes = bytes.subarray(0, at);
          break;
        case 1:
          bytes = Buffer.concat([bytes.subarray(0, at), Buffer.from([random(256)]), bytes.subarray(at)]);
          break;
        case 2:
          bytes = Buffer.concat([bytes.subarray(0, at), bytes.subarray(at + 1 + random(20))]);
          break;
        case 3:
          bytes = Buffer.concat([bytes, starts[random(starts.length)]]);
          break;
        default:
          for (let n = random(4); n >= 0; n--) bytes[random(bytes.length)] = [0, 1, 255, 128, random(256)][random(5)];
      }
      const [ours, theirs] = await Promise.all([look(ZipReader.load, bytes), look(JSZip.loadAsync, bytes)]);
      // JSZip also looks at a field for the comment of a file, that nobody reads
      const isOfComment = theirs.error && !ours.error && bytes.includes('uc');
      if (!isOfComment) expect(ours, bytes.toString('hex')).to.deep.equal(theirs);
      if (ours.list) count++;
    }
    // it is no test if none or all of them open
    expect(count).to.be.within(1000, 5000);
  });
});

describe('zip-reader.js corrects JSZip', () => {
  const load = async bytes => (await look(ZipReader.load, bytes)).list.map(({name, content}) => [name, content]);

  it('zip64 with more data after its numbers', async () => {
    const zip = rawZip([FILES[0]], {big: true});
    const at = zip.indexOf('PK\x06\x06');
    const more = [Buffer.from('\x01\0\x04\0\0\0abcd'), Buffer.concat([Buffer.from('\x01\0'), fields([[4, 0xfffffffa]])])];
    for (const data of more) {
      const longer = Buffer.concat([zip.subarray(0, at + 56), data, zip.subarray(at + 56)]);
      longer.writeUInt8(44 + data.length, at + 4);
      expect(await load(longer)).to.deep.equal([['a.txt', 'hello']]);
    }
  });

  it('a folder that only its Unix attributes say', async () => {
    const zip = rawZip([{name: 'a', method: 0, madeBy: 0x314, attributes: 0x41ed0000}, FILES[0]]);
    expect(await load(zip)).to.deep.equal([['a/', ''], ['a.txt', 'hello']]);
  });

  it('many files with one long name take no time', async () => {
    const name = 'x'.repeat(60000);
    const zip = rawZip([{name, data: '1'}, ...Array.from({length: 2000}, () => ({name: 'y', localName: '', content: Buffer.alloc(0), size: 0, place: 0}))]);
    expect(await look(ZipReader.load, zip)).to.deep.equal({error: 'Corrupted zip: the names are longer than the file'});
  });

  it('a file that says less than it has takes no memory', async () => {
    const content = zlib.deflateRawSync(Buffer.alloc(3e8), {level: 1});
    const {files} = await ZipReader.load(rawZip([{name: 'a', content, size: 10}]));
    // Bun counts the bytes above only when it collects, and that may be in the middle of the reading
    if (process.versions.bun) Bun.gc(true);
    let peak = 0;
    const timer = setInterval(() => (peak = Math.max(peak, process.memoryUsage().external)), 1);
    const start = process.memoryUsage().external;
    const error = await files.a.async('nodebuffer').catch(e => e);
    clearInterval(timer);
    expect(error.message).to.equal('Bug : uncompressed data size mismatch');
    expect(peak - start).to.be.below(2e7);
  });
});

describe('zip-builder.js writes as JSZip', () => {
  // The headers and the content. The bytes of deflate are those of another zlib, so their size may be another one
  const parse = bytes => {
    const records = [];
    const end = bytes.lastIndexOf('PK\x05\x06');
    if (end < 0) return {text: bytes.toString('latin1')};
    let at = bytes.readUInt32LE(end + 16);
    expect(at + bytes.readUInt32LE(end + 12)).to.equal(end);
    while (at < end) {
      const [nameLength, extraLength, commentLength] = [at + 28, at + 30, at + 32].map(where => bytes.readUInt16LE(where));
      const packed = bytes.readUInt32LE(at + 20);
      const place = bytes.readUInt32LE(at + 42);
      const next = at + 46 + nameLength + extraLength + commentLength;
      const start = place + 30 + bytes.readUInt16LE(place + 26) + bytes.readUInt16LE(place + 28);
      const isLate = !!(bytes.readUInt16LE(at + 8) & 8);
      const data = bytes.subarray(start, start + packed);
      const local = Buffer.from(bytes.subarray(place, start));
      const central = Buffer.from(bytes.subarray(at, next));
      const after = Buffer.from(bytes.subarray(start + packed, start + packed + (isLate ? 16 : 0)));
      if (after.length) expect(after.readUInt32LE(8)).to.equal(packed);
      expect(local.readUInt32LE(18)).to.equal(isLate ? 0 : packed);
      const method = central.readUInt16LE(10);
      for (const [part, where] of [[local, 18], [central, 20], [after, 8]]) if (part.length) part.writeUInt32LE(0, where);
      // the time
      [[local, 10], [central, 12]].forEach(([part, where]) => part.writeUInt16LE(0, where));
      central.writeUInt32LE(0, 42);
      const content = method === 8 ? zlib.inflateRawSync(data) : data;
      records.push([local, central, after, content].map(part => part.toString('latin1')));
      at = next;
    }
    return {records, count: bytes.readUInt16LE(end + 10), comment: bytes.toString('latin1', end + 20)};
  };
  const TEXT = {string: 'latin1', binarystring: 'latin1', base64: 'base64'};
  const build = async (add, options) => {
    const [ours, theirs] = [new ZipBuilder(), new JSZip()];
    add(ours);
    add(theirs);
    let expected;
    try {
      expected = await theirs.generateAsync(options);
    } catch (error) {
      const mine = await ours.generate(options).then(() => null, e => e);
      expect(mine && mine.message).to.equal(error.message);
      return error;
    }
    const encoding = TEXT[`${options.type}`.toLowerCase()];
    let bytes = await ours.generate(options);
    expect(Buffer.isBuffer(bytes)).to.equal(true);
    // a stream makes UTF-8 of a string
    if (encoding) bytes = Buffer.from(bytes.toString(), encoding);
    if (expected.arrayBuffer) expected = await expected.arrayBuffer();
    expected = typeof expected === 'string' ? Buffer.from(expected, encoding) : Buffer.from(expected);
    expect(parse(bytes)).to.deep.equal(parse(expected));
    return parse(bytes);
  };
  const ALL = zip => {
    zip.file('[Content_Types].xml', '<xml/>');
    zip.file('xl/worksheets/sheet1.xml', LONG);
    zip.file('xl/media/é.png', Buffer.from([1, 2, 255]));
    zip.file('xl/日本/a//b', 'é😀');
    zip.file('empty', '');
    zip.file('empty.bin', Buffer.alloc(0));
    zip.file('[Content_Types].xml', 'the last one');
    zip.file('data', 'aGVsbG8=', {base64: true});
    zip.file('/slash', 'x');
  };
  const node = {type: 'nodebuffer'};

  const options = {
    'nothing more': {},
    STORE: {compression: 'STORE'},
    DEFLATE: {compression: 'DEFLATE'},
    'small letters': {compression: 'deflate'},
    'level 1': {compression: 'DEFLATE', compressionOptions: {level: 1}},
    'level 9': {compression: 'DEFLATE', compressionOptions: {level: 9}},
    'level 0': {compression: 'DEFLATE', compressionOptions: {level: 0}},
    'level as a text': {compression: 'DEFLATE', compressionOptions: {level: '3'}},
    'no compressionOptions': {compression: 'DEFLATE', compressionOptions: null},
    streamFiles: {streamFiles: true},
    'streamFiles and DEFLATE': {streamFiles: true, compression: 'DEFLATE'},
    comment: {comment: 'about é'},
    'a comment that is null': {comment: null},
    encodeFileName: {encodeFileName: name => Buffer.from(name.replace(/[^ -~]/g, '_'))},
    'encodeFileName that gives a text': {encodeFileName: name => name.toLowerCase(), comment: 'ABC'},
    'encodeFileName that gives an array': {encodeFileName: name => Array.from(Buffer.from(name)), comment: 'ABC'},
    mimeType: {mimeType: 'application/x'},
    'an option that nobody knows': {hello: 1},
    'undefined is as if it was not there': {compression: undefined, platform: undefined, comment: undefined, encodeFileName: undefined, streamFiles: undefined},
    all: {compression: 'DEFLATE', compressionOptions: {level: 2}, streamFiles: true, comment: 'x', platform: 'UNIX', encodeFileName: name => `é${name}`},
  };
  ['DOS', 'UNIX', 'linux', 'darwin', 'freebsd', 'sunos', 'win32', 'other'].forEach(platform => (options[`platform ${platform}`] = {platform}));
  Object.keys(options).forEach(name => it(name, () => build(ALL, {...node, ...options[name]})));

  ['nodebuffer', 'uint8array', 'arraybuffer', 'array', 'string', 'binarystring', 'base64', 'NodeBuffer', 'blob'].forEach(type => {
    if (type !== 'blob' || typeof Blob !== 'undefined') it(`type ${type}`, () => build(ALL, {type}));
  });

  const wrong = {'another method': {compression: 'LZMA'}, 'no type': {type: ''}, 'another type': {type: 'text'}, 'a type that is unknown': {type: 'x'}};
  Object.keys(wrong).forEach(name =>
    it(`${name} is an error`, async () => expect(await build(ALL, {...node, ...wrong[name]})).to.be.an('error'))
  );

  it('no files', () => build(() => {}, node));

  it('all that has bytes', async () => {
    const bytes = Buffer.from([0, 1, 200, 255]);
    const all = [bytes, new Uint8Array(bytes), new Uint8Array(bytes).buffer, Array.from(bytes), Promise.resolve(bytes), Promise.resolve('\xe9'), null, undefined, []];
    if (typeof Blob !== 'undefined') all.push(new Blob([bytes]));
    await build(zip => all.forEach((data, i) => zip.file(`f${i}`, data)), node);
    await build(zip => all.forEach((data, i) => zip.file(`f${i}`, data)), {...node, compression: 'DEFLATE'});
  });

  it('a stream', async () => {
    const add = zip => zip.file('a', Readable.from([Buffer.from('one'), Buffer.from('two')], {objectMode: false}));
    const {records} = await build(add, node);
    expect(records[0][3]).to.equal('onetwo');
  });

  it('a stream with an error, and something without bytes', async () => {
    const add = zip => {
      const stream = new PassThrough();
      zip.file('a', stream);
      setTimeout(() => stream.destroy(new Error('mine')), 20);
    };
    expect((await build(add, node)).message).to.equal('mine');
    for (const data of [5, {}, new Date(0)]) {
      const zip = new ZipBuilder();
      zip.file('a', data);
      const error = await zip.generate(node).catch(e => e);
      expect(error.message).to.equal("Can't read the data of 'a'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?");
    }
  });

  it('base64', async () => {
    const of = text => build(zip => zip.file('a', text, {base64: true}), node);
    for (const text of ['aGVsbG8=', 'aGVs\nbG8=', 'aGVsbG8h', 'aGV-sbG8h', 'aA==']) await of(text);
    const own = async text => {
      const zip = new ZipBuilder();
      zip.file('a', text, {base64: true});
      return (await zip.generate(node).catch(e => e)).message;
    };
    // JSZip gives these to nobody before `generateAsync`, and Node ends the process
    expect(await own('data:image/png;base64,aGVs')).to.equal('Invalid base64 input, it looks like a data url.');
    expect(await own('aGVsb')).to.equal('Invalid base64 input, bad content length.');
  });

  it('a character of two parts at the end of a chunk of JSZip stays whole', async () => {
    const text = `${'x'.repeat((1 << 14) - 1)}😀`;
    const contentWith = async zip => (await look(JSZip.loadAsync, await zip)).list[0].content;
    const theirs = await contentWith(new JSZip().file('a', text).generateAsync(node));
    expect(Buffer.from(theirs, 'latin1').toString()).to.not.equal(text);
    const ours = new ZipBuilder();
    ours.file('a', text);
    expect(Buffer.from(await contentWith(ours.generate(node)), 'latin1').toString()).to.equal(text);
  });

  it('files that chance made', async () => {
    let seed = 7;
    const random = max => {
      seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
      return (seed >> 8) % max;
    };
    const pick = list => list[random(list.length)];
    for (let i = 0; i < 150; i++) {
      const files = Array.from({length: random(8)}, () => [
        Array.from({length: 1 + random(4)}, () => pick(['a', 'b', 'é', '', 'xl', '1', '日'])).join('/') || 'z',
        pick(['', 'text é', Buffer.from([random(256), 7]), 'x'.repeat(random(40000)), Array.from('123')]),
      ]);
      await build(zip => files.forEach(([name, data]) => zip.file(name, data)), {
        type: pick(['nodebuffer', 'base64', 'uint8array']),
        compression: pick(['STORE', 'DEFLATE']),
        compressionOptions: pick([null, {level: random(10)}]),
        streamFiles: pick([true, false]),
        platform: pick(['UNIX', 'DOS']),
        comment: pick(['', 'é', null]),
      });
    }
  });
});

// The engines leave these to zip-reader.js, that has to give the parts to encoding.js
(engines.engine ? describe : describe.skip)('a workbook that is not UTF-8 and has a damaged part', () => {
  const {strict} = engines;
  before(() => {
    engines.strict = false;
  });
  after(() => {
    engines.strict = strict;
  });

  const SHEET = 'xl/worksheets/sheet1.xml';
  const open = async (damaged, change) => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Série').addRow(['São Paulo', 1]);
    const {files} = await ZipReader.load(await workbook.xlsx.writeBuffer());
    const parts = [];
    for (const file of Object.values(files).filter(({dir}) => !dir)) {
      const {name} = file;
      const text = (await file.async('string')).replace('encoding="UTF-8"', 'encoding="UTF-16"');
      parts.push({name, data: Buffer.from(`\ufeff${text}`, 'utf16le'), ...(name === damaged ? change : {})});
    }
    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(rawZip(parts));
    return copy;
  };
  const junk = {content: Buffer.from('no deflate'), size: 500};

  it('opens if nothing needs it, and says so', async () => {
    const {worksheets, warnings} = await open('docProps/app.xml', junk);
    expect(worksheets[0].name).to.equal('Série');
    expect(worksheets[0].getRow(1).values.slice(1)).to.deep.equal(['São Paulo', 1]);
    expect(warnings.map(({message}) => message).join()).to.include('docProps/app.xml cannot be read');
  });

  it('gives an error with the name of the part', async () => {
    const {message} = await open(SHEET, junk).catch(error => error);
    expect(message).to.equal(`The file is damaged: ${SHEET} cannot be read (Bug : uncompressed data size mismatch)`);
  });

  it('and says that the part ends too early', async () => {
    const {message} = await open(SHEET, {data: Buffer.from('\ufeff<?xml version="1.0" encoding="UTF-16"?><worksheet><a', 'utf16le')}).catch(error => error);
    expect(message).to.equal(`The file is damaged: ${SHEET} ends too early`);
  });
});
