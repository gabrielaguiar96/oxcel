/* eslint-disable no-mixed-operators */
// A workbook with a password (MS-OFFCRYPTO): the whole .xlsx is encrypted, and is a stream of a container.
// Excel 2010 and later have the way called agile, and Excel 2007 the one called standard.
const crypto = require('crypto');
const cfb = require('../utils/cfb');
const soon = require('../utils/soon');
const {attributesOf, localOf} = require('./keep/xml');
const {mark} = require('./keep/about-cells');

const INFO = 'EncryptionInfo';
const PACKAGE = 'EncryptedPackage';
// Excel tries it by itself on each file, so nobody is asked for it
const USUAL = 'VelvetSweatshop';

const BLOCK_KEYS = {
  input: 'fea7d2763b4b9e79',
  value: 'd7aa0f6d3061344e',
  key: '146e0be7abacd0d6',
  hmacKey: '5fb2ad010cb9e1f6',
  hmacValue: 'a0677f02b22c8433',
};
Object.keys(BLOCK_KEYS).forEach(name => {
  BLOCK_KEYS[name] = Buffer.from(BLOCK_KEYS[name], 'hex');
});

const SEGMENT = 4096;
const SPINS = 100000;
// more than Excel takes. A file could ask for so many that nobody ever sees the end
const MOST_SPINS = 10000000;
// what comes between two of them has its turn
const SPINS_AT_ONCE = 20000;
const SEGMENTS_AT_ONCE = 256;

const wait = () => new Promise(resolve => soon(resolve));
const u32 = value => {
  const bytes = Buffer.alloc(4);
  bytes.writeUInt32LE(value, 0);
  return bytes;
};
const hashOf = (name, ...list) => {
  const hash = crypto.createHash(name);
  hash.update(Buffer.concat(list));
  return hash.digest();
};
const hmacOf = (name, key, data) => {
  const size = name === 'sha384' || name === 'sha512' ? 128 : 64;
  const start = Buffer.alloc(size);
  (key.length > size ? hashOf(name, key) : key).copy(start);
  const pad = byte => Buffer.from(start.map(value => value ^ byte)); // eslint-disable-line no-bitwise
  return hashOf(name, pad(0x5c), hashOf(name, pad(0x36), data));
};
// `size` bytes, with others after them if there are not so many
const fit = (bytes, size, filler) =>
  bytes.length >= size ? bytes.slice(0, size) : Buffer.concat([bytes, Buffer.alloc(size - bytes.length, filler)]);

const run = (make, mode, key, iv, data) => {
  const cipher = make(`aes-${key.length * 8}-${mode}`, key, iv);
  cipher.setAutoPadding(false);
  return Buffer.concat([cipher.update(data), cipher.final()]);
};
const open = (...args) => run(crypto.createDecipheriv, ...args);
const close = (...args) => run(crypto.createCipheriv, ...args);

const spin = async (name, salt, password, count) => {
  let hash = hashOf(name, salt, Buffer.from(password, 'utf16le'));
  for (let i = 0; i < count; i++) {
    hash = hashOf(name, u32(i), hash);
    if (i % SPINS_AT_ONCE === SPINS_AT_ONCE - 1) await wait(); // eslint-disable-line no-await-in-loop
  }
  return hash;
};

const passwordError = message => Object.assign(new Error(message), {code: 'OXCEL_PASSWORD'});
const unknown = what => passwordError(`The file has a password, in a way that oxcel does not know (${what})`);
const damaged = () => new Error('The file is damaged: what it says about its password is not whole');

// The package in segments, each with its own start
const eachSegment = async (work, {name, salt, blockSize}, key, data) => {
  const pieces = [];
  for (let at = 0, i = 0; at < data.length; at += SEGMENT, i++) {
    const iv = fit(hashOf(name, salt, u32(i)), blockSize, 0x36);
    pieces.push(work('cbc', key, iv, data.slice(at, at + SEGMENT)));
    if (i % SEGMENTS_AT_ONCE === SEGMENTS_AT_ONCE - 1) await wait(); // eslint-disable-line no-await-in-loop
  }
  return Buffer.concat(pieces);
};

// The size is before the content, whose last block has more than the content
const xlsxOf = (all, content) => {
  const size = all.readUInt32LE(0) + all.readUInt32LE(4) * 2 ** 32;
  // another file in it would be one more with a password, or an .xls
  if (size > content.length || content[0] !== 0x50 || content[1] !== 0x4b) throw damaged();
  return content.slice(0, size);
};
const blocksOf = all => {
  if (all.length < 8) throw damaged();
  const end = all.length - ((all.length - 8) % 16);
  return all.slice(8, end);
};

const HASHES = ['sha1', 'sha256', 'sha384', 'sha512'];
const TAGS = /<((?:[\w.-]+:)?(?:keyData|dataIntegrity|encryptedKey))(\s[^>]*)>/g;

// What the XML of the way called agile says, or undefined if something is missing
const parseXml = xml => {
  const found = {};
  for (const [, tag, text] of xml.matchAll(TAGS)) {
    const attributes = attributesOf(text);
    const name = localOf(tag);
    // a key for a certificate is one of these too, without rounds
    if (!found[name] && (name !== 'encryptedKey' || attributes.has('spinCount'))) found[name] = attributes;
  }
  const {keyData, encryptedKey, dataIntegrity} = found;
  if (!keyData || !encryptedKey) return undefined;
  const bytesOf = (attributes, name) => Buffer.from(attributes.get(name) || '', 'base64');
  const waysOf = attributes => ({
    name: (attributes.get('hashAlgorithm') || '').toLowerCase().replace('-', ''),
    cipher: `${attributes.get('cipherAlgorithm')} ${attributes.get('cipherChaining')}`,
    salt: bytesOf(attributes, 'saltValue'),
    keySize: attributes.get('keyBits') / 8,
    blockSize: +attributes.get('blockSize'),
    hashSize: +attributes.get('hashSize'),
  });
  const data = waysOf(keyData);
  const password = {
    ...waysOf(encryptedKey),
    spinCount: +encryptedKey.get('spinCount'),
    verifierInput: bytesOf(encryptedKey, 'encryptedVerifierHashInput'),
    verifierValue: bytesOf(encryptedKey, 'encryptedVerifierHashValue'),
    keyValue: bytesOf(encryptedKey, 'encryptedKeyValue'),
  };
  for (const {name, cipher, keySize, blockSize} of [data, password]) {
    const isKnown = HASHES.includes(name) && cipher === 'AES ChainingModeCBC' && [16, 24, 32].includes(keySize) && blockSize === 16;
    if (!isKnown) return {unknown: `${cipher} ${name}`};
  }
  const isWhole = ['verifierInput', 'verifierValue', 'keyValue'].every(name => password[name].length && password[name].length % 16 === 0);
  if (!isWhole || !(password.spinCount >= 0)) return undefined;
  const integrity = dataIntegrity && {
    key: bytesOf(dataIntegrity, 'encryptedHmacKey'),
    value: bytesOf(dataIntegrity, 'encryptedHmacValue'),
  };
  const hasIntegrity = integrity && [integrity.key, integrity.value].every(({length}) => length && length % 16 === 0);
  return {data, password, integrity: hasIntegrity ? integrity : undefined};
};

// Both give a function that takes a password, and gives the key or nothing if it is another password
const agile = info => {
  const {password: own} = info;
  if (own.spinCount > MOST_SPINS) throw unknown(`${own.spinCount} rounds`);
  return async password => {
    const hash = await spin(own.name, own.salt, password, own.spinCount);
    const iv = fit(own.salt, own.blockSize, 0x36);
    const part = (blockKey, data) => open('cbc', fit(hashOf(own.name, hash, blockKey), own.keySize, 0x36), iv, data);
    const input = part(BLOCK_KEYS.input, own.verifierInput).slice(0, own.salt.length);
    const value = part(BLOCK_KEYS.value, own.verifierValue).slice(0, own.hashSize);
    if (!hashOf(own.name, input).slice(0, own.hashSize).equals(value)) return undefined;
    return part(BLOCK_KEYS.key, own.keyValue).slice(0, info.data.keySize);
  };
};

const standard = bytes => {
  if (bytes.length < 12) throw damaged();
  const headerSize = bytes.readUInt32LE(8);
  const verifier = bytes.slice(12 + headerSize);
  if (headerSize < 32 || verifier.length < 72) throw damaged();
  const algorithm = bytes.readUInt32LE(20);
  const size = {0x660e: 16, 0x660f: 24, 0x6610: 32}[algorithm];
  if (!size) throw unknown(`algorithm 0x${algorithm.toString(16)}`);
  const salt = verifier.slice(4, 20);
  return async password => {
    const hash = hashOf('sha1', await spin('sha1', salt, password, 50000), u32(0));
    const half = byte => {
      const start = Buffer.alloc(64, byte);
      hash.forEach((value, i) => (start[i] ^= value)); // eslint-disable-line no-bitwise
      return hashOf('sha1', start);
    };
    const key = Buffer.concat([half(0x36), half(0x5c)]).slice(0, size);
    const input = open('ecb', key, null, verifier.slice(20, 36));
    const value = open('ecb', key, null, verifier.slice(40, 72));
    return hashOf('sha1', input).equals(value.slice(0, 20)) ? key : undefined;
  };
};

const find = async (keyOf, password) => {
  if (password !== undefined) {
    const key = await keyOf(String(password));
    if (key) return key;
  }
  const key = await keyOf(USUAL);
  if (key) return key;
  throw passwordError(
    password === undefined ? 'The file has a password. Give it in the option `password`' : 'The password of the file is another one'
  );
};

// The streams of an encrypted workbook, or undefined for another file with such a container, like an .xls
const streamsOf = bytes => {
  // an .xls has many of these files in it at most, and no such name
  if (!bytes.includes(Buffer.from(PACKAGE, 'utf16le'))) return undefined;
  let streams;
  try {
    streams = cfb.read(bytes);
  } catch (error) {
    // the reader of the .xls says what is wrong
    return undefined;
  }
  return streams.has(PACKAGE) && streams.has(INFO) ? streams : undefined;
};

const changedWarning = () =>
  mark({
    feature: 'parts',
    count: 1,
    message: 'The file was changed after somebody gave it its password, by a program that did not have the password, or it is damaged',
  });

// Excel takes no longer one
const LONGEST = 255;
const checkPassword = ({password} = {}) => {
  if (password === undefined) return;
  if (typeof password !== 'string' || !password || password.length > LONGEST) {
    throw new TypeError(`The option password must be a text of 1 to ${LONGEST} characters`);
  }
};

// Gives {bytes, isChanged}: the .xlsx, and if somebody changed it without the password
const decrypt = async (streams, password) => {
  const info = streams.get(INFO)();
  const all = streams.get(PACKAGE)();
  if (info.length < 8) throw damaged();
  const [major, minor] = [info.readUInt16LE(0), info.readUInt16LE(2)];
  if (major === 4 && minor === 4) {
    const parsed = parseXml(info.toString('utf8', 8));
    if (!parsed) throw damaged();
    if (parsed.unknown) throw unknown(parsed.unknown);
    const key = await find(agile(parsed), password);
    const {data, integrity} = parsed;
    const bytes = xlsxOf(all, await eachSegment(open, data, key, blocksOf(all)));
    if (!integrity) return {bytes};
    const part = (blockKey, value) => open('cbc', key, fit(hashOf(data.name, data.salt, blockKey), data.blockSize, 0x36), value);
    const hmacKey = part(BLOCK_KEYS.hmacKey, integrity.key).slice(0, data.hashSize);
    const hmac = part(BLOCK_KEYS.hmacValue, integrity.value).slice(0, data.hashSize);
    return {bytes, isChanged: !hmacOf(data.name, hmacKey, all).slice(0, data.hashSize).equals(hmac)};
  }
  if (minor === 2 && major >= 2 && major <= 4) {
    const key = await find(standard(info), password);
    return {bytes: xlsxOf(all, open('ecb', key, null, blocksOf(all)))};
  }
  throw unknown(`version ${major}.${minor}`);
};

// As Excel does it: AES with 256 bits and SHA-512
const encrypt = async (bytes, password) => {
  const name = 'sha512';
  const [salt, keySalt, input] = [16, 16, 16].map(size => crypto.randomBytes(size));
  const [key, hmacKey] = [32, 64].map(size => crypto.randomBytes(size));
  const hash = await spin(name, salt, String(password), SPINS);
  const own = (blockKey, data) => close('cbc', hashOf(name, hash, blockKey).slice(0, 32), salt, data);
  const data = {name, salt: keySalt, blockSize: 16};
  const size = Buffer.alloc(8);
  size.writeUInt32LE(bytes.length % 2 ** 32, 0);
  size.writeUInt32LE(Math.floor(bytes.length / 2 ** 32), 4);
  const whole = Buffer.concat([bytes, Buffer.alloc((16 - (bytes.length % 16)) % 16)]);
  const all = Buffer.concat([size, await eachSegment(close, data, key, whole)]);
  const part = (blockKey, value) => close('cbc', key, hashOf(name, keySalt, blockKey).slice(0, 16), value).toString('base64');
  const usual = 'saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" ' +
    'xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" ' +
    'xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">' +
    `<keyData ${usual} saltValue="${keySalt.toString('base64')}"/>` +
    `<dataIntegrity encryptedHmacKey="${part(BLOCK_KEYS.hmacKey, hmacKey)}" ` +
    `encryptedHmacValue="${part(BLOCK_KEYS.hmacValue, hmacOf(name, hmacKey, all))}"/>` +
    '<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    `<p:encryptedKey spinCount="${SPINS}" ${usual} saltValue="${salt.toString('base64')}" ` +
    `encryptedVerifierHashInput="${own(BLOCK_KEYS.input, input).toString('base64')}" ` +
    `encryptedVerifierHashValue="${own(BLOCK_KEYS.value, hashOf(name, input)).toString('base64')}" ` +
    `encryptedKeyValue="${own(BLOCK_KEYS.key, key).toString('base64')}"/>` +
    '</keyEncryptor></keyEncryptors></encryption>';
  const start = Buffer.from([4, 0, 4, 0, 0x40, 0, 0, 0]);
  return cfb.write([
    {name: INFO, data: Buffer.concat([start, Buffer.from(xml)])},
    {name: PACKAGE, data: all},
  ]);
};

module.exports = {streamsOf, decrypt, encrypt, checkPassword, changedWarning};
