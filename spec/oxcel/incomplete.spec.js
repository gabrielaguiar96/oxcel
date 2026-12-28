// What `allowIncomplete` gives of an .xlsx that ends too early, or has a bad part
const zlib = require('zlib');
const {PassThrough} = require('stream');
const zip = require('../../lib/engine/zip');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');

const LEFT = {allowIncomplete: true};
const SHEET = 'xl/worksheets/sheet1.xml';
const SECOND = 'xl/worksheets/sheet2.xml';
const STRINGS = 'xl/sharedStrings.xml';
const STYLES = 'xl/styles.xml';
const FIRST = ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', SHEET, SECOND, STRINGS];

const load = async (bytes, options) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes, options);
  return workbook;
};
const errorOf = (bytes, options) => load(bytes, options).then(() => 'no error', error => error);
const incompleteOf = ({warnings}) => warnings.filter(({feature}) => feature === 'incomplete');
const cellsOf = sheet => {
  const cells = {};
  sheet.eachRow(row => row.eachCell(cell => (cells[cell.address] = cell.value)));
  return cells;
};

// [{name, data}] of a file, in the order that Excel writes
const partsOf = async bytes => {
  const entries = await Promise.all(zip.list(Buffer.from(bytes)).map(async entry => ({name: entry.name, data: await zip.unpack(entry)})));
  const placeOf = ({name}) => (FIRST.includes(name) ? FIRST.indexOf(name) : FIRST.length);
  return entries.sort((a, b) => placeOf(a) - placeOf(b));
};
// `change` gives another entry for one of them, or nothing to leave it out
const pack = (parts, change = {}) =>
  zip.build(
    parts
      .map(({name, data}) => {
        const packed = zlib.deflateRawSync(data);
        const entry = {name, method: 8, crc: zip.crc32(data), size: data.length, data: [packed]};
        return change[name] ? change[name](entry, data) : entry;
      })
      .filter(Boolean)
  );
const withText = change => ({name}, data) => {
  const text = Buffer.from(change(data.toString()));
  return {name, method: 0, crc: zip.crc32(text), size: text.length, data: [text]};
};
// where the data of a part starts in the file, and where it ends
const placeOf = (bytes, name) => {
  const {data} = zip.list(bytes).find(entry => entry.name === name);
  const start = data.byteOffset - bytes.byteOffset;
  return {start, end: start + data.length};
};

describe('an .xlsx that is not complete', function() {
  this.timeout(60000);
  const {strict} = engines;
  let parts;
  let whole;
  let values;
  before(async () => {
    // an engine leaves these to the original code
    engines.strict = false;
    const workbook = new ExcelJS.Workbook();
    ['good', 'Sales & more'].forEach(name => {
      const sheet = workbook.addWorksheet(name);
      sheet.getColumn(3).numFmt = 'yyyy-mm-dd';
      for (let i = 1; i <= 300; i++) {
        sheet.addRow([i, `${name} ${i}`, new Date(Date.UTC(2020, 0, i)), {formula: 'A1*2', result: i / 7}, i % 2 === 0]);
      }
    });
    const image = workbook.addImage({buffer: Buffer.from('a picture that nobody packs, because it has no end'), extension: 'png'});
    workbook.worksheets[0].addImage(image, 'H1:I3');
    parts = await partsOf(await workbook.xlsx.writeBuffer());
    whole = pack(parts);
    values = Object.fromEntries((await load(whole)).worksheets.map(sheet => [sheet.name, cellsOf(sheet)]));
  });
  after(() => {
    engines.strict = strict;
  });

  // each cell is right, or in the list, or after the last one that could be read. Gives how many are right
  const check = workbook => {
    let right = 0;
    const warnings = incompleteOf(workbook);
    expect(warnings).not.to.deep.equal([]);
    expect(workbook.worksheets.map(({name}) => name)).to.deep.equal(Object.keys(values));
    workbook.worksheets.forEach(sheet => {
      const all = values[sheet.name];
      const found = cellsOf(sheet);
      const {cells = [], lastCell} = warnings.find(({worksheet}) => worksheet === sheet.name) || {cells: [], lastCell: 'E300'};
      const listed = new Set(cells);
      const last = lastCell ? sheet.getCell(lastCell) : {row: 0, col: 0};
      Object.keys(all).forEach(address => {
        const {row, col} = sheet.getCell(address);
        const isBefore = row < last.row || (row === last.row && col <= last.col);
        if (isBefore && !listed.has(address)) {
          expect(found[address], address).to.deep.equal(all[address]);
          right++;
        } else if (!isBefore) {
          expect(found[address], address).to.equal(undefined);
        }
      });
    });
    return right;
  };

  it('has all that comes before the place where the file ends', async () => {
    const {start} = placeOf(whole, SHEET);
    let most = 0;
    for (let i = 1; i < 30; i++) {
      const bytes = whole.subarray(0, start + 200 + Math.floor(((whole.length - start - 200) * i) / 30));
      const usual = await errorOf(bytes);
      expect(usual.message, i).to.match(/^Corrupted zip/);
      expect((await errorOf(bytes, {allowIncomplete: false})).message).to.equal(usual.message);
      const workbook = await load(bytes, LEFT);
      const right = check(workbook);
      expect(right, i).to.be.at.least(Math.min(most, 1));
      most = Math.max(most, right);
      // it can be written, and no part that it speaks of is missing
      if (i % 10 === 0) expect((await load(await workbook.xlsx.writeBuffer())).warnings).to.deep.equal([]);
    }
    expect(most).to.equal(3000);
  });

  it('says how much is not there, and where', async () => {
    const {start, end} = placeOf(whole, SECOND);
    const workbook = await load(whole.subarray(0, (start + end) >> 1), LEFT); // eslint-disable-line no-bitwise
    check(workbook);
    const [first, second, others, ...more] = incompleteOf(workbook);
    expect(more).to.deep.equal([]);
    expect(first).to.deep.include({worksheet: 'good', part: SHEET, count: 600, lastCell: 'E300'});
    expect(first.cells.slice(0, 4)).to.deep.equal(['B1', 'C1', 'B2', 'C2']);
    expect(first.message).to.match(/lacks at least 600 things\. The last cell that could be read is E300\./);
    expect(second).to.include({worksheet: 'Sales & more', part: SECOND});
    expect(second.count).to.equal(second.cells.length + 1);
    expect(others).to.equal(undefined);
    const {worksheets: [good]} = workbook;
    expect(good.getCell('B7').value).to.equal(null);
    // a date without its number format, as it is in the file
    expect(good.getCell('C1').value).to.equal(43831);
    expect(good.getCell('D7').value).to.deep.equal({formula: 'A1*2', result: 1});
  });

  it('has all the cells if only the end of the zip is lost', async () => {
    const last = zip.list(whole).map(({name}) => placeOf(whole, name).end).pop();
    for (const more of [0, 1, 50]) {
      const workbook = await load(whole.subarray(0, last + more), LEFT);
      expect(check(workbook)).to.equal(3000);
      const [{message, ...warning}] = incompleteOf(workbook);
      expect(warning).to.deep.equal({feature: 'incomplete', count: 1});
      expect(message).to.match(/it has no end/);
    }
  });

  it('takes the zeros at the end of a file that nobody finished for what they are', async () => {
    const {start, end} = placeOf(whole, SECOND);
    const middle = Math.floor((start + end) / 2);
    const workbook = await load(Buffer.concat([whole.subarray(0, middle), Buffer.alloc(whole.length - middle)]), LEFT);
    check(workbook);
    expect(workbook.worksheets[1].rowCount).to.be.above(50);
  });

  it('has all but the texts that are not there', async () => {
    const cut = {[STRINGS]: withText(text => text.slice(0, text.indexOf('good 3<') + 3))};
    const workbook = await load(pack(parts, cut), LEFT);
    check(workbook);
    const [first, , others] = incompleteOf(workbook);
    expect(first).to.include({worksheet: 'good', count: 298});
    expect(first.cells[0]).to.equal('B3');
    expect(others).to.include({part: STRINGS, count: 1});
    expect(['B1', 'B2', 'B3'].map(address => workbook.worksheets[0].getCell(address).value)).to.deep.equal(['good 1', 'good 2', null]);
    // the number of a text that the file does not have
    const wrong = await load(pack(parts, {[SHEET]: withText(text => text.replace('t="s"><v>0</v>', 't="s"><v>99999</v>'))}), LEFT);
    expect(incompleteOf(wrong)).to.have.lengthOf(1);
    expect(incompleteOf(wrong)[0]).to.deep.include({worksheet: 'good', count: 1, cells: ['B1'], lastCell: 'E300'});
  });

  it('has all but the number formats, if the styles are damaged', async () => {
    const workbook = await load(pack(parts, {[STYLES]: withText(text => text.slice(0, text.length / 2))}), LEFT);
    check(workbook);
    const [first] = incompleteOf(workbook);
    expect(first).to.include({count: 300, worksheet: 'good'});
    expect(first.cells.slice(0, 3)).to.deep.equal(['C1', 'C2', 'C3']);
  });

  it('has the cells before something that is no XML', async () => {
    const change = {[SHEET]: withText(text => text.replace(/<c r="B9"[^>]*>/, '$&<v <'))};
    const usual = await errorOf(pack(parts, change));
    expect(usual.part).to.equal(SHEET);
    const workbook = await load(pack(parts, change), LEFT);
    check(workbook);
    expect(incompleteOf(workbook)).to.have.lengthOf(1);
    expect(incompleteOf(workbook)[0]).to.include({worksheet: 'good', count: 1, lastCell: 'A9'});
  });

  it('has nothing of a part whose bytes are not those that were packed', async () => {
    const change = {
      // it unpacks without an error, and a number is another one
      [SHEET]: ({name, crc}, data) => {
        const text = Buffer.from(data.toString().replace('<v>7</v>', '<v>8</v>'));
        return {name, method: 0, crc, size: text.length, data: [text]};
      },
    };
    // without its end, so that the usual reader gives an error
    const workbook = await load(pack(parts, change).subarray(0, -40), LEFT);
    expect(cellsOf(workbook.worksheets[0])).to.deep.equal({});
    expect(cellsOf(workbook.worksheets[1])).to.deep.equal(values['Sales & more']);
    const [first] = incompleteOf(workbook);
    expect(first).to.include({worksheet: 'good', part: SHEET, count: 1});
    expect(first.message).to.match(/none of its cells could be read/);
  });

  it('has the sheets of a stream, whose sizes come after the data', async () => {
    const stream = new PassThrough();
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk));
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useSharedStrings: false});
    const sheet = writer.addWorksheet('one');
    for (let i = 0; i < 5000; i++) sheet.addRow([i, `text ${i}`]).commit();
    await writer.commit();
    const bytes = Buffer.concat(chunks);
    const list = zip.list(bytes);
    // the workbook comes last in this one. So it is put before the sheet, and all else stays
    const entries = list.sort((a, b) => /workbook|rels|Types/.test(b.name) - /workbook|rels|Types/.test(a.name)); // eslint-disable-line no-self-compare
    const pieces = entries.map(({name, crc, size, data}) => {
      const head = Buffer.alloc(30);
      head.writeUInt32LE(0x04034b50, 0);
      head.writeUInt16LE(8, 6);
      head.writeUInt16LE(8, 8);
      head.writeUInt16LE(name.length, 26);
      const after = Buffer.alloc(16);
      [0x08074b50, crc, data.length, size].forEach((number, i) => after.writeUInt32LE(number, 4 * i));
      return Buffer.concat([head, Buffer.from(name), data, after]);
    });
    const all = Buffer.concat(pieces);
    const whole5000 = (await load(all, LEFT)).worksheets[0];
    expect(whole5000.rowCount).to.equal(5000);
    const at = all.indexOf(SHEET) + 5000;
    const workbook = await load(all.subarray(0, at), LEFT);
    const [one] = workbook.worksheets;
    expect(one.rowCount).to.be.within(200, 4999);
    one.eachRow((row, i) => expect(row.getCell(1).value).to.equal(i - 1));
    expect(incompleteOf(workbook)[0]).to.include({worksheet: 'one', count: 1});
  });

  it('takes the names of the parts from the workbook, and knows a cell by its place', async () => {
    const book = new ExcelJS.Workbook();
    book.addWorksheet('a').addRow([1, 'text', 3]);
    const named = (await partsOf(await book.xlsx.writeBuffer())).map(({name, data}) => ({
      name: name === SHEET ? 'xl/worksheets/hoja.xml' : name,
      data: name.endsWith('.rels') ? Buffer.from(data.toString().replace('worksheets/sheet1.xml', 'worksheets/hoja.xml')) : data,
    }));
    const xml =
      '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row><x:c><x:v>1</x:v></x:c>' +
      '<x:c t="s"><x:v>7</x:v></x:c></x:row><x:row><x:c><x:v>4</x:v></x:c><x:c><x:v>5<';
    const workbook = await load(pack(named, {'xl/worksheets/hoja.xml': withText(() => xml)}), LEFT);
    expect(cellsOf(workbook.worksheets[0])).to.deep.equal({A1: 1, A2: 4});
    expect(incompleteOf(workbook)[0]).to.deep.include({part: 'xl/worksheets/hoja.xml', cells: ['B1'], lastCell: 'A2', count: 2});
  });

  it('has a list of 1,000 cells, and the count of all', async () => {
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet('a');
    for (let i = 0; i < 1500; i++) sheet.addRow([i, `text ${i}`]);
    const workbook = await load(pack(await partsOf(await book.xlsx.writeBuffer()), {[STRINGS]: withText(() => '<sst>')}), LEFT);
    const [{cells, count}] = incompleteOf(workbook);
    expect(cells).to.have.lengthOf(1000);
    expect(count).to.equal(1500);
  });

  it('changes nothing of a file that is good', async () => {
    const [one, two] = [await load(whole), await load(whole, LEFT)];
    expect(two.model).to.deep.equal(one.model);
    expect(two.warnings).to.deep.equal([]);
  });

  it('takes no part of a workbook that is inside this one', async () => {
    const inner = pack(parts);
    const outer = pack([...parts.filter(({name}) => !name.startsWith('xl/')), {name: 'xl/embeddings/a.xlsx', data: inner}], {
      'xl/embeddings/a.xlsx': ({name, crc, size}) => ({name, method: 0, crc, size, data: [inner]}),
    });
    const cut = outer.subarray(0, outer.indexOf(inner) + inner.length);
    expect((await errorOf(cut, LEFT)).message).to.equal((await errorOf(cut)).message);
  });

  it('is still an error if nothing of the data is there, or if it could be wrong', async () => {
    const same = async bytes => {
      const [usual, left] = [await errorOf(bytes), await errorOf(bytes, LEFT)];
      expect(usual).to.be.an.instanceof(Error);
      expect(left.message).to.equal(usual.message);
      expect(left.part).to.equal(usual.part);
    };
    // no cell
    await same(whole.subarray(0, placeOf(whole, SHEET).start));
    // nobody knows the sheets
    await same(whole.subarray(0, placeOf(whole, 'xl/workbook.xml').end - 9));
    await same(pack(parts, {'xl/workbook.xml': withText(text => text.slice(0, -20))}));
    await same(pack(parts, {'xl/_rels/workbook.xml.rels': withText(text => `${text.slice(0, text.indexOf('worksheets'))}<`)}));
    // nothing of Excel
    await same(Buffer.from('<html>not found</html>'.repeat(20)));
    await same(whole.subarray(0, 10));
    await same(Buffer.alloc(0));
    // two sheets with one name, and nobody knows which of them is the right one
    await same(pack([...parts, {name: SHEET, data: Buffer.from('<worksheet><sheetData/></worksheet>')}]).subarray(0, -40));
    // a password of the zip
    const locked = Buffer.from(whole.subarray(0, -40));
    locked[6] = 1;
    await same(locked);
  });

  it('has the same limits', async () => {
    const cut = whole.subarray(0, -40);
    expect((await errorOf(cut, {...LEFT, maxRows: 10})).message).to.match(/^Max row count/);
    const {OXCEL_MAX_UNPACKED_MB: before} = process.env;
    process.env.OXCEL_MAX_UNPACKED_MB = 1;
    try {
      // 20 MB of spaces
      const big = pack(parts, {[SHEET]: ({name}) => {
        const data = Buffer.alloc(20 * 1024 * 1024, 32);
        return {name, method: 8, crc: zip.crc32(data), size: data.length, data: [zlib.deflateRawSync(data)]};
      }});
      const error = await errorOf(big.subarray(0, -40), LEFT);
      expect(error.code).to.equal('OXCEL_MEMORY');
      expect(error.message).to.match(/OXCEL_MAX_UNPACKED_MB/);
    } finally {
      if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
      else process.env.OXCEL_MAX_UNPACKED_MB = before;
    }
  });
});
