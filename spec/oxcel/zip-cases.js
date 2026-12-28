// Each way to zip-reader.js and zip-builder.js, that had JSZip before: {name: async ExcelJS => {}}. They use nothing
// but the library that they get, so that they also run without the packages for the tests.
/* global Blob */
const assert = require('assert');
const {Readable, PassThrough, Stream} = require('stream');
const zlib = require('zlib');
const {rawZip, unicodePath} = require('./raw-zip');

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');
const NOTE = 'a note';

const make = (ExcelJS, image = {buffer: PNG}) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S');
  sheet.addRow(['é😀', 1.5, new Date(Date.UTC(2020, 1, 2))]);
  sheet.getCell('A1').note = NOTE;
  if (image) sheet.addImage(workbook.addImage({extension: 'png', ...image}), 'B2:C3');
  return workbook;
};
const check = (workbook, hasImage = true) => {
  const sheet = workbook.getWorksheet('S');
  assert.strictEqual(sheet.getCell('A1').value, 'é😀');
  assert.strictEqual(sheet.getCell('B1').value, 1.5);
  assert.strictEqual(+sheet.getCell('C1').value, Date.UTC(2020, 1, 2));
  assert.strictEqual([].concat(sheet.getCell('A1').note.texts || sheet.getCell('A1').note).map(part => part.text || part).join(''), NOTE);
  if (hasImage) assert(PNG.equals(Buffer.from(workbook.model.media[0].buffer)));
};
const read = async (ExcelJS, data, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(data, options);
  return workbook;
};

// [{name, data}] of a zip that the library wrote
const filesOf = bytes => {
  const files = [];
  const end = bytes.lastIndexOf('PK\x05\x06');
  for (let at = bytes.readUInt32LE(end + 16); at < end; ) {
    const nameEnd = at + 46 + bytes.readUInt16LE(at + 28);
    const place = bytes.readUInt32LE(at + 42);
    const start = place + 30 + bytes.readUInt16LE(place + 26) + bytes.readUInt16LE(place + 28);
    const content = bytes.subarray(start, start + bytes.readUInt32LE(at + 20));
    const name = bytes.toString('utf8', at + 46, nameEnd);
    files.push({name, data: bytes.readUInt16LE(at + 10) ? zlib.inflateRawSync(content) : content});
    at = nameEnd + bytes.readUInt16LE(at + 30) + bytes.readUInt16LE(at + 32);
  }
  return files.filter(({name}) => !name.endsWith('/'));
};
const parts = async ExcelJS => filesOf(await make(ExcelJS).xlsx.writeBuffer());
const messageOf = promise =>
  promise.then(
    () => 'no error',
    ({message}) => message
  );

const cases = {};

// ---- `load` of a file that the engines do not take
const UNUSUAL = {
  'bytes before the zip': files => rawZip(files, {before: 'MZ'}),
  'bytes after the zip': files => rawZip(files, {after: 'more'}),
  zip64: files => rawZip(files, {big: true}),
  'names in a field': files => rawZip(files.map(({name, data}) => ({name: `${name}_`, data, flags: 0, extra: unicodePath(Buffer.from(`${name}_`), name)}))),
  'names that are not simple': files => rawZip(files.map(({name, data}) => ({name: `./x/..//${name}`, data}))),
  'another name before each file': files => rawZip(files.map(({name, data}) => ({name: name.replace(/\//g, '\\'), localName: name, data}))),
  'two files with one name': files => rawZip([{name: 'xl/workbook.xml', data: 'an old one'}, ...files]),
  'folders without a slash': files => rawZip([{name: 'xl', method: 0, attributes: 0x10}, ...files]),
};
Object.keys(UNUSUAL).forEach(name => {
  cases[`load: ${name}`] = async ExcelJS => check(await read(ExcelJS, UNUSUAL[name](await parts(ExcelJS))));
});
cases['load: another method, a password, a cut file, no zip'] = async ExcelJS => {
  const files = await parts(ExcelJS);
  const [first, ...others] = files;
  const errors = [
    [rawZip([{...first, method: 9}, ...others]), `Corrupted zip : compression \\x09\\x00 unknown (inner file : ${first.name})`],
    [rawZip([{...first, flags: 1}, ...others]), 'Encrypted zip are not supported'],
    [rawZip(files).subarray(0, -40), "Corrupted zip: can't find end of central directory"],
    [Buffer.from('some text, and no zip'), /^Can't find end of central directory : is this a zip file \?/],
  ];
  for (const [bytes, expected] of errors) {
    const message = await messageOf(read(ExcelJS, bytes));
    if (typeof expected === 'string') assert.strictEqual(message, expected);
    else assert(expected.test(message), message);
  }
};
cases['load: a part whose size is a lie'] = async ExcelJS => {
  const files = await parts(ExcelJS);
  const wrong = rawZip(files.map(file => (file.name === 'xl/workbook.xml' ? {...file, size: 20} : file)));
  const message = await messageOf(read(ExcelJS, wrong));
  assert(/^The file is damaged: xl\/workbook.xml .*Bug : uncompressed data size mismatch/.test(message), message);
};
cases['load: all that has bytes, and base64'] = async ExcelJS => {
  const bytes = rawZip(await parts(ExcelJS));
  const exact = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.length);
  const all = [bytes, new Uint8Array(bytes), exact, bytes.toString('latin1'), Array.from(bytes), Promise.resolve(bytes)];
  if (typeof Blob !== 'undefined') all.push(new Blob([bytes]));
  for (const data of all) check(await read(ExcelJS, data));
  check(await read(ExcelJS, bytes.toString('base64'), {base64: true}));
  const cannot = "Can't read the data of 'the loaded zip file'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?";
  for (const data of [undefined, {}, 5]) assert.strictEqual(await messageOf(read(ExcelJS, data)), cannot);
  assert.strictEqual(await messageOf(read(ExcelJS, new PassThrough())), "JSZip can't accept a stream when loading a zip file.");
};
cases['load: a limit that no engine knows'] = async ExcelJS =>
  check(await read(ExcelJS, await make(ExcelJS).xlsx.writeBuffer(), {maxRows: 1.5}));
cases['read: streams of all kinds'] = async ExcelJS => {
  const bytes = rawZip(await parts(ExcelJS), {before: 'x'});
  const old = () => {
    const stream = new Stream();
    setImmediate(() => {
      stream.emit('data', bytes);
      stream.emit('end');
    });
    return stream;
  };
  for (const open of [() => Readable.from([bytes.subarray(0, 99), bytes.subarray(99)]), old]) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.read(open());
    check(workbook);
  }
};
// lib/isolated runs in another process
cases['listSheets of an unusual zip'] = async ExcelJS => {
  const {sheets} = await ExcelJS.listSheets(rawZip(await parts(ExcelJS), {before: 'x'}));
  assert.deepStrictEqual(sheets.map(({name}) => name), ['S']);
};

// ---- a workbook that the engines do not write
const OPTIONS = {
  comment: {comment: 'about é'},
  platform: {platform: 'UNIX'},
  streamFiles: {streamFiles: true},
  'small letters': {compression: 'deflate'},
  'a level that is a text': {compressionOptions: {level: '9'}},
  encodeFileName: {encodeFileName: name => Buffer.from(name)},
  mimeType: {mimeType: 'application/zip'},
  uint8array: {type: 'uint8array'},
  arraybuffer: {type: 'arraybuffer'},
  array: {type: 'array'},
  all: {compression: 'STORE', streamFiles: true, platform: 'DOS', comment: 'x', type: 'nodebuffer'},
};
const writeTo = async (workbook, options) => {
  const out = new PassThrough();
  const chunks = [];
  out.on('data', chunk => chunks.push(chunk));
  const end = new Promise(resolve => out.on('end', resolve));
  await workbook.xlsx.write(out, options);
  await end;
  return Buffer.concat(chunks);
};
Object.keys(OPTIONS).forEach(name => {
  cases[`zip option: ${name}`] = async ExcelJS => {
    const options = {zip: OPTIONS[name]};
    check(await read(ExcelJS, await make(ExcelJS).xlsx.writeBuffer(options)));
    check(await read(ExcelJS, await writeTo(make(ExcelJS), options)));
  };
});
cases['zip option: base64'] = async ExcelJS => {
  const text = (await make(ExcelJS).xlsx.writeBuffer({zip: {type: 'base64'}})).toString();
  assert(/^UEsDB[A-Za-z0-9+/]+=*$/.test(text));
  check(await read(ExcelJS, text, {base64: true}));
};
cases['zip option: a wrong one is an error of the call'] = async ExcelJS => {
  const errors = {
    'LZMA is not a valid compression method !': {compression: 'LZMA'},
    'text is not supported by this platform': {type: 'text'},
    'No output type specified.': {type: ''},
  };
  for (const message of Object.keys(errors)) {
    assert.strictEqual(await messageOf(make(ExcelJS).xlsx.writeBuffer({zip: errors[message]})), message);
    assert.strictEqual(await messageOf(make(ExcelJS).xlsx.write(new PassThrough(), {zip: errors[message]})), message);
  }
};
const PICTURES = {
  array: () => Array.from(PNG),
  promise: () => Promise.resolve(PNG),
  stream: () => Readable.from([PNG.subarray(0, 9), PNG.subarray(9)], {objectMode: false}),
};
if (typeof Blob !== 'undefined') PICTURES.Blob = () => new Blob([PNG]);
Object.keys(PICTURES).forEach(name => {
  cases[`a picture that is a ${name}`] = async ExcelJS =>
    check(await read(ExcelJS, await make(ExcelJS, {buffer: PICTURES[name]()}).xlsx.writeBuffer()));
});
cases['a picture without bytes'] = async ExcelJS =>
  assert.strictEqual(
    await messageOf(make(ExcelJS, {buffer: {}}).xlsx.writeBuffer()),
    "Can't read the data of 'xl/media/image1.png'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?"
  );
cases['a workbook with a `model` of the user'] = async ExcelJS => {
  const workbook = make(ExcelJS);
  const {get} = Object.getOwnPropertyDescriptor(ExcelJS.Workbook.prototype, 'model');
  Object.defineProperty(workbook, 'model', {get});
  check(await read(ExcelJS, await workbook.xlsx.writeBuffer()));
};

// ---- the streams
cases['WorkbookWriter and WorkbookReader'] = async ExcelJS => {
  const {WorkbookWriter, WorkbookReader} = ExcelJS.stream.xlsx;
  const workbook = new WorkbookWriter({});
  workbook.addWorksheet('S').addRow(['a', 1]).commit();
  await workbook.commit();
  const bytes = workbook.stream.read();
  const again = new WorkbookWriter({});
  again.addWorksheet('S').addRow(['a', 1]).commit();
  await again.commit();
  for (const input of [Readable.from([bytes]), again.stream]) {
    const rows = [];
    for await (const sheet of new WorkbookReader(input, {})) for await (const row of sheet) rows.push(row.values.slice(1));
    assert.deepStrictEqual(rows, [['a', 1]]);
  }
};

module.exports = cases;
