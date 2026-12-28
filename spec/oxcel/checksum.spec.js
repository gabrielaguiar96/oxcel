// A part that has other bytes than its checksum in the zip says, but that can still be read. ExcelJS says nothing.
const zlib = require('zlib');
const {PassThrough} = require('stream');
const JSZip = require('jszip');
const {everything, pack} = require('./everything');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');
const zip = verquire('engine/zip');
const {readRows} = verquire('isolated');

const SHEET = 'xl/worksheets/sheet1.xml';
const STRINGS = 'xl/sharedStrings.xml';
const CALC_CHAIN = 'xl/calcChain.xml';
const TYPES = '[Content_Types].xml';

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const flip = crc => (crc % 2 ? crc - 1 : crc + 1);

// `change` gives what is not usual in the entry of a part
const rebuild = async (bytes, change) =>
  zip.build(
    await Promise.all(
      zip.list(Buffer.from(bytes)).map(async entry => {
        const content = await zip.unpack(entry);
        const {text, ...other} = change(entry, content) || {};
        const data = text === undefined ? content : Buffer.from(text);
        // the checksum of the old text
        return {name: entry.name, method: 8, crc: zip.crc32(content), size: data.length, data: [zlib.deflateRawSync(data)], ...other};
      })
    )
  );
const withText = (name, from, to) => (entry, content) => {
  if (entry.name !== name) return undefined;
  const text = content.toString();
  expect(text).to.contain(from);
  return {text: text.replace(from, to)};
};
const withCrc = (isWanted, crcOf = flip) => (entry, content) => (isWanted(entry.name) ? {crc: crcOf(zip.crc32(content))} : undefined);
const aboutSum = ({warnings}) => warnings.filter(({message}) => message.includes('checksum'));

describe('the checksum of a part of a file', function() {
  this.timeout(60000);
  // without this function of Node nobody looks, because it would take too long
  const mayLook = engines.engine && engines.engine.name === 'rust' ? true : !!zlib.crc32;
  const {strict} = engines;
  let bytes;
  before(async function() {
    if (!mayLook) this.skip();
    engines.strict = false;
    const workbook = new ExcelJS.Workbook();
    ['Good', 'Bad'].forEach(name => {
      const sheet = workbook.addWorksheet(name);
      sheet.addRow([name === 'Bad' ? 1234 : 5, 'a text', new Date(Date.UTC(2024, 1, 3))]);
    });
    bytes = Buffer.from(await workbook.xlsx.writeBuffer());
  });
  after(() => {
    engines.strict = strict;
  });

  it('gives a warning with the sheet where a value is another one, and the workbook opens', async () => {
    const SECOND = 'xl/worksheets/sheet2.xml';
    const workbook = await load(await rebuild(bytes, withText(SECOND, '1234', '1834')));
    expect(workbook.worksheets.map(sheet => sheet.getCell('A1').value)).to.deep.equal([5, 1834]);
    expect(workbook.warnings).to.deep.equal([
      {
        feature: 'parts',
        worksheet: 'Bad',
        count: 1,
        message: `${SECOND} is not what was written: its checksum is wrong, so a value in it may be another one`,
      },
    ]);
  });

  it('gives a warning for the texts, the styles and the workbook, and all of them are read', async () => {
    const changes = [
      [STRINGS, 'a text', 'a next', workbook => workbook.worksheets[0].getCell('B1').value, 'a next'],
      ['xl/workbook.xml', 'Good', 'Gold', workbook => workbook.worksheets[0].name, 'Gold'],
      ['xl/styles.xml', '<styleSheet', '<styleSheet ', workbook => workbook.worksheets[0].getCell('C1').type, ExcelJS.ValueType.Date],
    ];
    for (const [name, from, to, get, expected] of changes) {
      const workbook = await load(await rebuild(bytes, withText(name, from, to)));
      expect(get(workbook)).to.equal(expected);
      expect(workbook.warnings.map(({message}) => message.split(' ')[0])).to.deep.equal([name]);
    }
  });

  it('gives no warning for the right one, or for a zero', async () => {
    expect((await load(bytes)).warnings).to.deep.equal([]);
    expect((await load(await rebuild(bytes, withCrc(() => true, () => 0)))).warnings).to.deep.equal([]);
  });

  it('loses nothing, whatever the part is', async () => {
    const all = await pack(everything());
    const names = zip.list(Buffer.from(all)).map(({name}) => name);
    const whole = await load(all);
    const other = await load(await rebuild(all, withCrc(() => true)));
    expect(other.warnings.filter(({message}) => !message.includes('checksum'))).to.deep.equal(whole.warnings);
    const parts = aboutSum(other).map(({message}) => message.split(' ')[0]);
    // the original code does not read all of them
    const isPicture = name => name.startsWith('xl/media/');
    const pictures = names.filter(isPicture);
    expect(pictures).not.to.deep.equal([]);
    expect(parts.filter(isPicture)).to.deep.equal([]);
    if (engines.engine) expect(parts.sort()).to.deep.equal(names.filter(name => name !== CALC_CHAIN && !isPicture(name)).sort());
    else expect(parts).to.include.members([SHEET, STRINGS, 'xl/styles.xml', 'xl/charts/chart1.xml']);
    expect(parts).not.to.include(CALC_CHAIN);

    const usual = await JSZip.loadAsync(await whole.xlsx.writeBuffer());
    const written = await JSZip.loadAsync(await other.xlsx.writeBuffer());
    expect(Object.keys(written.files)).to.deep.equal(Object.keys(usual.files));
    const isSame = name => !usual.files[name].dir && name !== 'docProps/core.xml';
    for (const name of Object.keys(usual.files).filter(isSame)) {
      // each file gets new ids for its rules
      const [now, before] = await Promise.all(
        [written, usual].map(async file => (await file.file(name).async('binarystring')).replace(/id="\{[-0-9A-F]{36}\}"/g, ''))
      );
      expect(now === before, name).to.equal(true);
    }
  });

  describe('of a picture', () => {
    const picture = name => name.startsWith('xl/media/');
    const [ONE, TWO] = [1, 2].map(n => Buffer.from(`\x89PNG\r\n\x1a\n${`${n}`.repeat(200)}`, 'latin1'));
    const withPictures = async change => {
      const workbook = await load(bytes);
      [ONE, TWO].forEach((buffer, i) =>
        workbook.worksheets[i].addImage(workbook.addImage({buffer, extension: 'png'}), 'D1:E5')
      );
      return rebuild(Buffer.from(await workbook.xlsx.writeBuffer()), change);
    };
    const messages = workbook => aboutSum(workbook).map(({message}) => message);
    const SECOND =
      'xl/media/image2.png is not what was written: its checksum is wrong, so the picture may be another one';
    const second = name => name === 'xl/media/image2.png';

    it('is looked at when the workbook is written, once', async function() {
      if (!engines.engine) this.skip();
      const workbook = await load(await withPictures(withCrc(second)));
      expect(workbook.warnings).to.deep.equal([]);
      for (let i = 0; i < 2; i++) {
        const next = await load(await workbook.xlsx.writeBuffer());
        expect(workbook.warnings).to.deep.equal([{feature: 'parts', count: 1, message: SECOND}]);
        expect(Buffer.compare(next.media[1].buffer, TWO)).to.equal(0);
        // the new file has the right one
        await next.xlsx.writeBuffer();
        expect(next.warnings).to.deep.equal([]);
      }
    });

    it('is looked at in a stream, and in a file that only ZipReader can read', async function() {
      if (!engines.engine) this.skip();
      const file = await withPictures(withCrc(second));
      const workbook = await load(Buffer.concat([Buffer.from('#!/bin/sh\n'), file]));
      expect(workbook.warnings).to.deep.equal([]);
      const stream = new PassThrough();
      stream.resume();
      await workbook.xlsx.write(stream);
      expect(messages(workbook)).to.deep.equal([SECOND]);
    });

    it('says nothing for the right one, a zero, or a new picture', async () => {
      const files = [await withPictures(() => {}), await withPictures(withCrc(picture, () => 0))];
      for (const file of files) {
        const workbook = await load(file);
        await workbook.xlsx.writeBuffer();
        expect(workbook.warnings).to.deep.equal([]);
      }
      const workbook = await load(await withPictures(withCrc(picture)));
      workbook.media.forEach(medium => (medium.buffer = Buffer.from(ONE)));
      await workbook.xlsx.writeBuffer();
      expect(workbook.warnings).to.deep.equal([]);
      // another file in the same workbook
      await workbook.xlsx.load(bytes);
      await workbook.xlsx.writeBuffer();
      expect(workbook.warnings).to.deep.equal([]);
    });

    it('has the name that it has in the file', async function() {
      if (!engines.engine) this.skip();
      const rename = text => text.replace(/media\/image2\.png/g, 'media/photo.png');
      const file = await withPictures(({name}, content) => {
        if (second(name)) return {name: 'xl/media/photo.png', crc: 1};
        return /rels$/.test(name) ? {text: rename(content.toString()), crc: 0} : undefined;
      });
      const workbook = await load(file);
      await workbook.xlsx.writeBuffer();
      expect(messages(workbook)).to.deep.equal([SECOND.replace('image2', 'photo')]);
    });
  });

  // the engines change such a file before they read it
  it('is that of the file if its parts have other names', async () => {
    const names = new Map([[SHEET, 'xl/worksheets/first.xml'], ['xl/_rels/workbook.xml.rels', 'xl/_rels/book.xml.rels'], ['xl/workbook.xml', 'xl/book.xml']]);
    const rename = text => text.replace('worksheets/sheet1.xml', 'worksheets/first.xml').replace(/xl\/workbook\.xml/, 'xl/book.xml');
    const file = await rebuild(bytes, ({name}, content) => {
      const text = /rels$|^\[/.test(name) ? rename(content.toString()) : content.toString();
      const isBad = name !== STRINGS;
      return {name: names.get(name) || name, text, crc: zip.crc32(Buffer.from(isBad ? `${text} ` : text))};
    });
    const workbook = await load(file);
    expect(workbook.worksheets.map(sheet => sheet.getCell('A1').value)).to.deep.equal([5, 1234]);
    const found = aboutSum(workbook).map(({worksheet, message}) => [message.split(' ')[0], worksheet]);
    expect(found).to.deep.include(['xl/worksheets/first.xml', 'Good']);
    expect(found).to.deep.include(['xl/book.xml', undefined]);
    expect(found).to.deep.include(['xl/_rels/book.xml.rels', undefined]);
    expect(found).to.deep.include([TYPES, undefined]);
    expect(found.map(([name]) => name)).not.to.include(STRINGS);
    expect(new Set(found.map(([name]) => name)).size).to.equal(found.length);
  });

  it('is that of the file if a part is not UTF-8', async function() {
    // the original code reads only UTF-8
    if (!engines.engine) this.skip();
    const utf16 = content => Buffer.from(`\ufeff${content.toString().replace('UTF-8', 'UTF-16')}`, 'utf16le');
    for (const isBad of [false, true]) {
      const file = await rebuild(bytes, ({name}, content) => {
        if (name !== SHEET) return undefined;
        const text = utf16(content);
        return {text, crc: zip.crc32(text) - (isBad ? 1 : 0)};
      });
      const workbook = await load(file);
      expect(workbook.worksheets.map(sheet => sheet.getCell('A1').value)).to.deep.equal([5, 1234]);
      expect(workbook.warnings.map(({worksheet, message}) => [worksheet, message.split(' ')[0]])).to.deep.equal(
        isBad ? [['Good', SHEET]] : []
      );
    }
  });

  it('is known too if only ZipReader can read the zip', async function() {
    if (!zlib.crc32) this.skip();
    const file = await rebuild(bytes, withText(SHEET, '<v>5</v>', '<v>6</v>'));
    // something before the first part
    const workbook = await load(Buffer.concat([Buffer.from('#!/bin/sh\n'), file]));
    expect(workbook.worksheets[0].getCell('A1').value).to.equal(6);
    expect(workbook.warnings.map(({worksheet, message}) => [worksheet, message.split(' ')[0]])).to.deep.equal([['Good', SHEET]]);
    expect((await load(Buffer.concat([Buffer.from('#!/bin/sh\n'), bytes]))).warnings).to.deep.equal([]);
  });

  it('changes nothing for `allowIncomplete` if the file opens', async () => {
    const file = await rebuild(bytes, withText(SHEET, '<v>5</v>', '<v>6</v>'));
    const workbook = await load(file, {allowIncomplete: true});
    expect(workbook.worksheets[0].getCell('A1').value).to.equal(6);
    expect(workbook.warnings.map(({feature}) => feature)).to.deep.equal(['parts']);
  });

  it('is in the warnings of another process, for the sheets that somebody wants', async function() {
    if (!engines.engine) this.skip();
    const file = await rebuild(bytes, withText(SHEET, '<v>5</v>', '<v>6</v>'));
    const warningsOf = async sheets => {
      let list;
      for await (const {warnings} of readRows(file, {sheets})) list = warnings;
      return list.map(({worksheet}) => worksheet);
    };
    expect(await warningsOf(['Good'])).to.deep.equal(['Good']);
    expect(await warningsOf(['Bad'])).to.deep.equal([]);
  });
});
