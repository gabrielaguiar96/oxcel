// A workbook that is encrypted with a password
const crypto = require('crypto');
const fs = require('fs');
const os = require('os');
const path = require('path');

const ExcelJS = verquire('exceljs');
const cfb = verquire('utils/cfb');
const {encrypt, decrypt, streamsOf} = verquire('xlsx/encrypted');
const {readRows, listSheets} = verquire('isolated');

const PASSWORD = 'sénha 1 😀';
const USUAL = 'VelvetSweatshop';

const book = () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Prices');
  sheet.addRow(['name', 'price']);
  sheet.addRow(['café', 12.5]);
  workbook.addWorksheet('Other').getCell('A1').value = 1;
  return workbook;
};
const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const errorOf = promise => promise.then(() => ({}), error => error);
const u32 = (...values) => {
  const bytes = Buffer.alloc(values.length * 4);
  values.forEach((value, i) => bytes.writeUInt32LE(value, i * 4));
  return bytes;
};

// The way of Excel 2007. msoffcrypto-tool opens what comes out of it
const standard = (bytes, password, bits = 128) => {
  const sha1 = (...list) => crypto.createHash('sha1').update(Buffer.concat(list)).digest();
  const salt = crypto.randomBytes(16);
  let hash = sha1(salt, Buffer.from(password, 'utf16le'));
  for (let i = 0; i < 50000; i++) hash = sha1(u32(i), hash);
  hash = sha1(hash, u32(0));
  const half = byte => sha1(Buffer.alloc(64, byte).map((value, i) => (i < 20 ? value ^ hash[i] : value))); // eslint-disable-line no-bitwise
  const key = Buffer.concat([half(0x36), half(0x5c)]).slice(0, bits / 8);
  const close = data => {
    const cipher = crypto.createCipheriv(`aes-${bits}-ecb`, key, null);
    cipher.setAutoPadding(false);
    return cipher.update(Buffer.concat([data, Buffer.alloc((16 - (data.length % 16)) % 16)]));
  };
  const input = crypto.randomBytes(16);
  const name = Buffer.from('Microsoft Enhanced RSA and AES Cryptographic Provider\0', 'utf16le');
  const header = Buffer.concat([u32(0x24, 0, {128: 0x660e, 192: 0x660f, 256: 0x6610}[bits], 0x8004, bits, 0x18, 0, 0), name]);
  const verifier = Buffer.concat([u32(16), salt, close(input), u32(20), close(sha1(input))]);
  return cfb.write([
    {name: 'EncryptionInfo', data: Buffer.concat([Buffer.from([3, 0, 2, 0]), u32(0x24, header.length), header, verifier])},
    {name: 'EncryptedPackage', data: Buffer.concat([u32(bytes.length, 0), close(bytes)])},
  ]);
};

describe('a workbook with a password', () => {
  it('is written and read again', async () => {
    const bytes = await book().xlsx.writeBuffer({password: PASSWORD});
    expect(bytes.slice(0, 4).toString('hex')).to.equal('d0cf11e0');
    expect(bytes.includes('Prices')).to.equal(false);
    const again = await load(bytes, {password: PASSWORD});
    expect(again.getWorksheet('Prices').getCell('A2').value).to.equal('café');
    expect(again.getWorksheet('Prices').getCell('B2').value).to.equal(12.5);
    expect(again.warnings).to.deep.equal([]);
    // it is not in a new file unless somebody says so
    expect((await again.xlsx.writeBuffer()).slice(0, 2).toString()).to.equal('PK');
  });

  it('goes to a file and to a stream, and comes from them', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-'));
    const file = path.join(folder, 'a.xlsx');
    await book().xlsx.writeFile(file, {password: PASSWORD});
    const fromFile = new ExcelJS.Workbook();
    await fromFile.xlsx.readFile(file, {password: PASSWORD});
    expect(fromFile.getWorksheet('Prices').rowCount).to.equal(2);
    const out = fs.createWriteStream(file);
    const isDone = new Promise(resolve => out.on('finish', resolve));
    await book().xlsx.write(out, {password: 'b', zip: {compression: 'STORE'}});
    out.end();
    await isDone;
    const fromStream = new ExcelJS.Workbook();
    await fromStream.xlsx.read(fs.createReadStream(file), {password: 'b'});
    expect(fromStream.getWorksheet('Other').getCell('A1').value).to.equal(1);
  });

  it('gives an error with a code without its password', async () => {
    const bytes = await book().xlsx.writeBuffer({password: PASSWORD});
    const without = await errorOf(load(bytes));
    expect([without.code, without.message]).to.deep.equal(['OXCEL_PASSWORD', 'The file has a password. Give it in the option `password`']);
    const wrong = await errorOf(load(bytes, {password: 'Sénha 1 😀'}));
    expect([wrong.code, wrong.message]).to.deep.equal(['OXCEL_PASSWORD', 'The password of the file is another one']);
    // who gives one for a file that has none gets the file
    expect((await load(await book().xlsx.writeBuffer(), {password: 'a'})).worksheets.length).to.equal(2);
  });

  it('opens by itself with the password that Excel tries', async () => {
    const bytes = await book().xlsx.writeBuffer({password: USUAL});
    expect((await load(bytes)).worksheets.length).to.equal(2);
    expect((await load(bytes, {password: 'a'})).worksheets.length).to.equal(2);
  });

  it('opens from LibreOffice, and from Excel 2007', async () => {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(path.join(__dirname, 'data/password-libreoffice.xlsx'), {password: 'outra'});
    expect(workbook.getWorksheet('Prices').getCell('A2').value).to.equal('café');
    expect(workbook.warnings).to.deep.equal([]);
    const bytes = await book().xlsx.writeBuffer();
    for (const bits of [128, 192, 256]) {
      const again = await load(standard(bytes, PASSWORD, bits), {password: PASSWORD}); // eslint-disable-line no-await-in-loop
      expect(again.getWorksheet('Prices').getCell('B2').value).to.equal(12.5);
    }
    expect((await errorOf(load(standard(bytes, 'a'), {password: 'b'}))).code).to.equal('OXCEL_PASSWORD');
  });

  it('can have any size', async () => {
    // the last has more places than the start of the container has room for
    for (const size of [2, 15, 16, 17, 4087, 4088, 4096, 5000, 8000000]) {
      const bytes = Buffer.concat([Buffer.from('PK'), crypto.randomBytes(size - 2)]);
      const {bytes: again, isChanged} = await decrypt(streamsOf(await encrypt(bytes, 'a')), 'a'); // eslint-disable-line no-await-in-loop
      expect(again.equals(bytes), size).to.equal(true);
      expect(isChanged).to.equal(false);
    }
  });

  it('has a warning if somebody changed it without the password', async () => {
    const content = Buffer.from(await book().xlsx.writeBuffer());
    const bytes = await encrypt(content, 'a');
    // the end of the last block, that has no bytes of the file
    const {length} = streamsOf(bytes).get('EncryptedPackage')();
    const streams = new Map([...streamsOf(bytes)].map(([name, get]) => [name, get()]));
    const all = Buffer.from(streams.get('EncryptedPackage'));
    const longer = Buffer.concat([all, Buffer.alloc(16)]);
    expect(length % 16).to.equal(8);
    const changed = cfb.write([
      {name: 'EncryptionInfo', data: streams.get('EncryptionInfo')},
      {name: 'EncryptedPackage', data: longer},
    ]);
    const workbook = await load(changed, {password: 'a'});
    expect(workbook.worksheets.length).to.equal(2);
    expect(workbook.warnings.map(({feature}) => feature)).to.deep.equal(['parts']);
    const {warnings} = await listSheets(changed, {password: 'a'});
    expect(warnings).to.be.an('array');
  });

  it('gives an error if it is damaged', async () => {
    const bytes = await encrypt(Buffer.from(await book().xlsx.writeBuffer()), 'a');
    for (const size of [600, 1500, 3000, bytes.length - 600]) {
      const error = await errorOf(load(bytes.slice(0, size), {password: 'a'})); // eslint-disable-line no-await-in-loop
      expect(error, size).to.be.an.instanceof(Error);
    }
    const info = Buffer.from(streamsOf(bytes).get('EncryptionInfo')());
    const data = streamsOf(bytes).get('EncryptedPackage')();
    const withInfo = change => cfb.write([{name: 'EncryptionInfo', data: change(info)}, {name: 'EncryptedPackage', data}]);
    const swap = (from, to) => all => Buffer.from(all.toString('latin1').replace(from, to), 'latin1');
    const slow = await errorOf(load(withInfo(swap('spinCount="100000"', 'spinCount="4000000000"')), {password: 'a'}));
    expect(slow.message).to.match(/does not know \(4000000000 rounds\)/);
    const other = await errorOf(load(withInfo(swap(/cipherAlgorithm="AES"/g, 'cipherAlgorithm="RC2"')), {password: 'a'}));
    expect([other.code, other.message]).to.deep.equal([
      'OXCEL_PASSWORD',
      'The file has a password, in a way that oxcel does not know (RC2 ChainingModeCBC sha512)',
    ]);
    expect((await errorOf(load(withInfo(all => all.slice(0, 40)), {password: 'a'}))).message).to.match(/damaged/);
  });

  it('is read in another process', async () => {
    const bytes = await book().xlsx.writeBuffer({password: PASSWORD});
    const rows = [];
    for await (const block of readRows(bytes, {password: PASSWORD, sheets: ['Prices']})) rows.push(...block.rows.map(({values}) => values.slice(1)));
    expect(rows).to.deep.equal([['name', 'price'], ['café', 12.5]]);
    const {sheets} = await listSheets(bytes, {password: PASSWORD});
    expect(sheets.map(({name}) => name)).to.deep.equal(['Prices', 'Other']);
    expect((await errorOf(listSheets(bytes))).code).to.equal('OXCEL_PASSWORD');
    expect((await errorOf(listSheets(bytes, {password: 'a'}))).code).to.equal('OXCEL_PASSWORD');
    expect((await errorOf(listSheets(bytes, {password: 1}))).message).to.match(/password must be a text/);
  });

  it('needs a password that Excel takes, before a file is opened', async () => {
    for (const password of ['', 'a'.repeat(256), 5, null]) {
      expect((await errorOf(book().xlsx.writeBuffer({password}))).message).to.match(/1 to 255 characters/); // eslint-disable-line no-await-in-loop
    }
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-')), 'a.xlsx');
    fs.writeFileSync(file, 'old');
    expect((await errorOf(book().xlsx.writeFile(file, {password: ''}))).message).to.match(/1 to 255 characters/);
    expect(fs.readFileSync(file, 'utf8')).to.equal('old');
    expect(() => new ExcelJS.stream.xlsx.WorkbookWriter({filename: file, password: 'a'})).to.throw('cannot write a file with a password');
  });
});
