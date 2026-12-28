// WorkbookReader against the original ExcelJS: the same files must give the same events.
const fs = require('fs');
const os = require('os');
const path = require('path');
const {PassThrough, Readable} = require('stream');
const zlib = require('zlib');
const JSZip = require('jszip');
const Original = require('exceljs-original');
const {corpus, originalReader} = require('./oracle');
const {random, operations, apply} = require('./random-sheet');
const {knownOfStyle} = require('./known-changes');

const ExcelJS = verquire('exceljs');
const StreamBuf = verquire('utils/stream-buf');

const {WorkbookReader} = ExcelJS.stream.xlsx;
const OriginalReader = originalReader();
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';

const ALL = {worksheets: 'emit', sharedStrings: 'cache', hyperlinks: 'emit', styles: 'cache', entries: 'emit'};

const FONT = ['bold', 'italic', 'size', 'family', 'outline', 'vertAlign'];
// NaN and dates that are wrong are not the same as null
const plain = value =>
  JSON.stringify(value, function(key, item) {
    if (typeof item === 'number' && !Number.isFinite(item)) return String(item);
    if (this[key] instanceof Date) return `date ${this[key].getTime()}`;
    // ExcelJS forgets the results that are 0, false or ''
    if (key === 'result' && !item) return undefined;
    // and has only a part of the fonts in a text. There is a test for all of them
    if (key === 'richText') return item.map(({font, text}) => ({text, font: font && FONT.map(name => font[name])}));
    return item === undefined ? 'undefined' : knownOfStyle(key, item);
  });

const rowOf = row => {
  const cells = [];
  row.eachCell({includeEmpty: true}, cell => {
    cells.push([cell.address, cell.type, cell.value, cell.style, cell.numFmt, cell.formula && !cell.result ? '' : cell.text]);
  });
  return [row.number, row.height, row.style, row.values, cells, row.dimensions];
};

// All that a reader gives. After an error only the list of what came before it
const eventsOf = async (Reader, input, options = ALL, each = async () => {}) => {
  const list = [];
  const reader = new Reader(input, options);
  reader.on('entry', entry => list.push(['entry', entry]));
  try {
    for await (const {eventType, value, ...others} of reader.parse()) {
      if (eventType === 'worksheet') {
        list.push(['worksheet', value.id, value.name, value.state]);
        for await (const events of value.parse()) {
          for (const event of events) {
            list.push([event.eventType, event.eventType === 'row' ? rowOf(event.value) : event.value]);
            await each();
          }
        }
        list.push(['end', value.dimensions, value.hyperlinks, (value.columns || []).length]);
      } else if (eventType === 'hyperlinks') {
        value.on('hyperlink', link => list.push(['link', link]));
        await value.read();
      } else {
        list.push(['other', eventType, others, value]);
      }
    }
  } catch (error) {
    list.push(['error']);
    return {list: list.map(plain), error};
  }
  // ExcelJS does not say what a name is if it is not a list of ranges
  ((reader.model && reader.model.definedNames) || []).forEach(name => {
    delete name.formula;
    delete name.attributes;
  });
  list.push(['workbook', reader.sharedStrings, reader.model, reader.properties, reader.workbookRels]);
  return {list: list.map(plain)};
};

// For a cell with the formula of another cell, ExcelJS has `''`. stream-warnings.spec.js has the tests of what
// it is. The rest of the row must be the same
const withoutShared = (actual, expected) => {
  if (actual === expected || !expected || !expected.startsWith('["row",') || !expected.includes('"formula":""')) return actual;
  const [ours, theirs] = [actual, expected].map(text => JSON.parse(text));
  const [, [, , , values, cells]] = ours;
  const [, [, , , otherValues, otherCells]] = theirs;
  const change = (list, i, other) => {
    if (list[i] && list[i].formula && other && other.formula === '') list[i].formula = '';
  };
  (values || []).forEach((value, i) => change(values, i, otherValues[i]));
  cells.forEach((cell, i) => {
    const other = otherCells[i];
    if (!other || !cell[2] || !cell[2].formula) return;
    change(cell, 2, other[2]);
    // without a formula it is some object, and its text is the JSON of it
    if (!cell[2].formula) [cell[1], cell[5]] = [other[1], other[5]];
  });
  return JSON.stringify(ours);
};

const expectSame = (actual, expected) => {
  if (actual.error && !expected.error) throw actual.error;
  for (let i = 0; i < Math.max(actual.list.length, expected.list.length); i++) {
    expect(withoutShared(actual.list[i], expected.list[i]), `event ${i}`).to.equal(expected.list[i]);
  }
  if (expected.error) expect(!!actual.error).to.equal(true);
};

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-read-'));
const toFile = buffer => {
  const filename = path.join(dir, 'a.xlsx');
  fs.writeFileSync(filename, buffer);
  return filename;
};

// a stream with chunks of any size
const inPieces = (buffer, size) => {
  const pieces = [];
  for (let at = 0; at < buffer.length; at += size) pieces.push(buffer.subarray(at, at + size));
  return Readable.from(pieces, {objectMode: false});
};

const same = async (buffer, options) => {
  const expected = await eventsOf(OriginalReader, inPieces(buffer, 1e6), options);
  expectSame(await eventsOf(WorkbookReader, toFile(buffer), options), expected);
  expectSame(await eventsOf(WorkbookReader, inPieces(buffer, 777), options), expected);
  expectSame(await eventsOf(WorkbookReader, inPieces(buffer, 1e6), options), expected);
  return expected;
};

const book = async work => {
  const wb = new Original.Workbook();
  await work(wb);
  return wb.xlsx.writeBuffer();
};

// a file with this XML in its sheet. Without `order`, the strings come before the sheet
const withXml = async (sheet, {strings, order, compression = 'DEFLATE', stream} = {}) => {
  const zip = await JSZip.loadAsync(
    await book(wb => {
      const ws = wb.addWorksheet('one');
      ws.addRow(['a', 'b & c', {richText: [{text: 'r'}, {font: {bold: true}, text: 'x'}]}, new Date(1.6e12), 1.5]);
      ws.getCell('E1').numFmt = '0.00';
      ws.getRow(1).font = {italic: true};
      ws.getCell('F2').value = 'other';
    })
  );
  const files = {};
  for (const name of Object.keys(zip.files)) if (!zip.files[name].dir) files[name] = await zip.file(name).async('nodebuffer');
  if (sheet !== undefined) files['xl/worksheets/sheet1.xml'] = sheet;
  if (strings !== undefined) files['xl/sharedStrings.xml'] = strings;
  const names = Object.keys(files).filter(name => !/sheet1\.xml$/.test(name));
  if (order === 'sheet first') names.unshift('xl/worksheets/sheet1.xml');
  else names.push('xl/worksheets/sheet1.xml');
  const out = new JSZip();
  names.forEach(name => out.file(name, files[name], {createFolders: false}));
  return out.generateAsync({type: 'nodebuffer', compression, streamFiles: !!stream});
};

const sheetWith = rows => `<?xml version="1.0"?>\n<worksheet ${MAIN}><sheetData>${rows}</sheetData></worksheet>`;

describe('WorkbookReader, the same as ExcelJS', function() {
  this.timeout(60000);

  corpus().forEach(({name, buffer}) => {
    it(name, async () => {
      await same(buffer);
      await same(buffer, {...ALL, hyperlinks: 'cache', styles: 'ignore'});
    });
  });

  it('all the options', async () => {
    const buffer = await withXml();
    for (const sharedStrings of ['cache', 'emit', 'ignore']) {
      for (const styles of ['cache', 'ignore']) {
        for (const hyperlinks of ['cache', 'emit', 'ignore']) {
          for (const worksheets of ['emit', 'ignore']) {
            await same(buffer, {sharedStrings, styles, hyperlinks, worksheets, entries: 'ignore'});
          }
        }
      }
    }
    await same(buffer, {});
  });

  it('random sheets of both writers', async () => {
    for (let seed = 1; seed <= (+process.env.OXCEL_SEEDS || 40); seed++) {
      const {workbook} = apply(Original, operations(seed, 40));
      try {
        await same(await workbook.xlsx.writeBuffer());
      } catch (error) {
        error.message = `seed ${seed}: ${error.message}`;
        throw error;
      }
    }
  });

  const CELLS = {
    'types of value':
      '<c r="A1"><v>1</v></c><c r="B1" t="n"><v>-1.5e3</v></c><c r="C1" t="b"><v>1</v></c><c r="D1" t="b"><v>0</v></c>' +
      '<c r="E1" t="e"><v>#N/A</v></c><c r="F1" t="str"><v>a &amp; b</v></c><c r="G1" t="s"><v>1</v></c>' +
      '<c r="H1" t="inlineStr"><is><t>in &lt; line</t></is></c><c r="I1" t="s"><v>2</v></c><c r="J1" t="d"><v>2020-01-01</v></c>',
    'cells without a value': '<c r="A1"/><c r="B1" s="1"/><c r="C1"></c><c r="D1" s="1"></c><c r="F1" s="999"/>',
    'values without text':
      '<c r="A1"><v></v></c><c r="B1"><v/></c><c r="C1" t="str"><v></v></c><c r="D1" t="s"><v></v></c>' +
      '<c r="E1" t="inlineStr"><is><t></t></is></c><c r="F1" t="inlineStr"><is/></c><c r="G1" t="b"><v></v></c><c r="H1" t="e"><v></v></c>',
    'odd values': '<c r="A1"><v>x</v></c><c r="B1"><v>1x</v></c><c r="C1" t="b"><v>2</v></c><c r="D1" t="s"><v>99</v></c><c r="E1" t="s"><v>-1</v></c><c r="F1"><v>-0</v></c><c r="G1"><v>1e999</v></c>',
    formulas:
      '<c r="A1"><f>B1+1</f><v>2</v></c><c r="B1" t="str"><f>"&lt;"</f><v>&lt;</v></c><c r="C1"><f>C2</f></c><c r="D1" t="b"><f>TRUE</f><v>1</v></c>' +
      '<c r="E1" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="F1"><f t="shared" ref="F1:G1" si="0">A1</f><v>1</v></c><c r="G1"><f t="shared" si="0"/><v>3</v></c>' +
      '<c r="H1"><f></f><v>1</v></c><c r="I1" s="1"><f>NOW()</f><v>44000</v></c><c r="J1" t="str"><f>A1</f><v></v></c><c r="K1"><f t="array" ref="K1">A1</f><v>0</v></c><c r="L1"><f/></c>',
    'white space':
      '\n <c r="A1" t="str">\n<v>a</v></c>\n<c r="B1" t="str"><v> b </v></c> <c r="C1"> <f>A1</f><v>1</v></c><c r="D1" t="inlineStr"><is> <t>x</t> </is></c>\r\n<c r="E1" t="str"><v>a\r\nb\rc</v></c>',
    'rich text in the cell':
      '<c r="A1" t="inlineStr"><is><r><t>a</t></r><r><rPr><b/></rPr><t>b</t></r></is></c><c r="B1" t="str"><v>&lt;b&gt;</v></c><c r="C1" t="str"><v>a<!-- no -->b</v></c><c r="D1"><v>1</v><extLst/></c>',
    'cells out of order': '<c r="C1"><v>3</v></c><c r="A1"><v>1</v></c><c r="C1" s="1"/><c r="B1" t="str"><v>x</v></c><c r="B1"><v>5</v></c>',
    entities: '<c r="A1" t="str"><v>&#65;&#x1F600;&quot;&apos;</v></c><c r="B1" t="str"><v>é 😀</v></c>',
  };
  Object.keys(CELLS).forEach(name => {
    it(name, async () => {
      for (const attributes of ['', ' s="1"', ' s="2" ht="20.5"', ' hidden="1" outlineLevel="1"', ' s="77"']) {
        const xml = sheetWith(`<row r="1"${attributes}>${CELLS[name]}</row><row r="3"/><row r="4"></row>`);
        const {error} = await same(await withXml(xml));
        if (error) throw error;
        await same(await withXml(xml), {sharedStrings: 'ignore', styles: 'cache', worksheets: 'emit'});
      }
    });
  });

  const SHEETS = {
    'no rows': `<worksheet ${MAIN}><sheetData/></worksheet>`,
    'no sheetData': `<worksheet ${MAIN}><cols><col min="1" max="2" width="9"/></cols></worksheet>`,
    'a comment before the rows': `<worksheet ${MAIN}><!-- <sheetData> --><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`,
    'a comment in the rows': sheetWith('<row r="1"><c r="A1"><v>1</v></c></row><!-- x --><row r="2"><c r="A2"><v>2</v></c></row>'),
    'a prefix': `<x:worksheet xmlns:x="a"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>`,
    'hyperlinks before the rows': `<worksheet ${MAIN} xmlns:r="r"><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks><sheetData><row r="1"><c r="A1" t="str"><v>a</v></c><c r="B1"><f>A1</f><v>2</v></c></row></sheetData></worksheet>`,
    'hyperlinks after the rows': `<worksheet ${MAIN} xmlns:r="r"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks></worksheet>`,
    'a row without a number': sheetWith('<row r="1"><c r="A1"><v>1</v></c></row><row><c r="A2"><v>1</v></c></row>'),
    'a cell without an address': sheetWith('<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c><v>1</v></c></row>'),
    'an address of another row': sheetWith('<row r="1"><c r="A7"><v>1</v></c></row>'),
    'rows out of order': sheetWith('<row r="5"><c r="A5"><v>1</v></c></row><row r="2"><c r="A2"><v>1</v></c></row>'),
    'a cut sheet': sheetWith('<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>1').slice(0, -30),
    'wrong XML after a row': sheetWith('<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"></v></c></row>'),
    'wrong XML after the rows': `<worksheet ${MAIN}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></nothing>`,
    'a byte order mark': `\ufeff${sheetWith('<row r="1"><c r="A1"><v>1</v></c></row>')}`,
    nothing: '',
  };
  Object.keys(SHEETS).forEach(name => {
    it(name, async () => {
      for (const order of [undefined, 'sheet first']) {
        const buffer = await withXml(SHEETS[name], {order});
        // the original gives the rows of a chunk only if all of it is good, so with an error
        // there may be more rows here
        const expected = await eventsOf(OriginalReader, inPieces(buffer, 1e6));
        const actual = await eventsOf(WorkbookReader, toFile(buffer));
        if (expected.error) {
          const n = expected.list.length - 1;
          expect(actual.list.slice(0, n)).to.deep.equal(expected.list.slice(0, n));
          expect(!!actual.error).to.equal(true);
        } else {
          expectSame(actual, expected);
          await same(buffer, {...ALL, hyperlinks: 'cache'});
        }
      }
    });
  });

  const STRINGS = {
    simple: '<si><t>a</t></si><si><t xml:space="preserve"> b </t></si><si><t>_x000D_ &amp;amp;</t></si>',
    empty: '<si><t></t></si><si/><si><t/></si><si><t>after</t></si>',
    rich:
      '<si><t>a</t></si><si><r><rPr><b/><i/><u/><sz val="9"/><color rgb="FF00"/><rFont val="Arial"/><family val="2"/></rPr><t>x</t></r><r><t>y</t></r></si><si><t>c</t><rPh sb="0" eb="1"><t>ph</t></rPh></si>',
    spaces: '\n<si>\n<t>a</t>\n</si>\n<si><t>b</t></si>\n',
    'a comment': '<si><t>a</t></si><!-- <si> --><si><t>b</t></si>',
  };
  Object.keys(STRINGS).forEach(name => {
    it(`shared strings: ${name}`, async () => {
      const cells = [0, 1, 2, 3].map(i => `<c r="${'ABCD'[i]}1" t="s"><v>${i}</v></c>`).join('');
      const strings = `<?xml version="1.0"?><sst ${MAIN}>${STRINGS[name]}</sst>`;
      for (const order of [undefined, 'sheet first']) {
        const buffer = await withXml(sheetWith(`<row r="1">${cells}</row>`), {strings, order});
        const {error} = await same(buffer);
        if (error) throw error;
        await same(buffer, {...ALL, sharedStrings: 'emit'});
      }
    });
  });

  it('long sheets, also with rows that no engine knows', async () => {
    const row = i =>
      `<row r="${i}"${i % 50 ? '' : ' s="1" ht="30"'}><c r="A${i}"><v>${i / 4}</v></c><c r="B${i}" t="s"><v>${i % 3}</v></c><c r="C${i}" t="str"><v>João ${i} 😀</v></c><c r="D${i}" s="${i % 3}"><v>${40000 + i}</v></c></row>`;
    const rows = Array.from({length: 6000}, (_, i) => row(i + 1));
    for (const [order, stream, compression] of [
      [undefined, false, 'DEFLATE'],
      ['sheet first', true, 'DEFLATE'],
      ['sheet first', false, 'STORE'],
      ['sheet first', true, 'STORE'],
    ]) {
      const {error} = await same(await withXml(sheetWith(rows.join('')), {order, stream, compression}));
      if (error) throw error;
    }
    rows[5000] = `<!-- here -->${rows[7000]}`;
    const {error} = await same(await withXml(sheetWith(rows.join('\n')), {order: 'sheet first', stream: true}));
    if (error) throw error;
  });

  const long = () =>
    withXml(
      sheetWith(Array.from({length: 60000}, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c><c r="B${i + 1}"><v>${Math.sin(i)}</v></c></row>`).join('')),
      {stream: true}
    );
  const inputs = {'a file': toFile, 'a stream': buffer => inPieces(buffer, 5000)};

  Object.keys(inputs).forEach(name => {
    it(`stops early, and leaves nothing open: ${name}`, async () => {
      const buffer = await long();
      const input = inputs[name](buffer);
      const reader = new WorkbookReader(input, {});
      let count = 0;
      for await (const ws of reader) {
        for await (const row of ws) {
          count += row.getCell(1).value;
          if (row.number === 3) break;
        }
        break;
      }
      expect(count).to.equal(3);
      if (name === 'a file') {
        await new Promise(resolve => setTimeout(resolve, 50));
        expect(reader.stream.destroyed).to.equal(true);
      } else {
        // a request must still be able to answer
        expect(input.destroyed).to.equal(false);
      }
    });

    it(`goes on to the next sheet when nobody reads one: ${name}`, async () => {
      const buffer = await book(wb => {
        ['one', 'two', 'three'].forEach(sheet => {
          const ws = wb.addWorksheet(sheet);
          for (let i = 0; i < 9000; i++) ws.addRow([i, `text ${i}`]);
        });
      });
      const names = [];
      const iterators = [];
      for await (const ws of new WorkbookReader(inputs[name](buffer), {})) {
        names.push(ws.name);
        const rows = ws[Symbol.asyncIterator]();
        // some start and stop, and go on after the end
        if (ws.name !== 'two') iterators.push([rows, (await rows.next()).value.number]);
      }
      expect(names).to.deep.equal(['one', 'two', 'three']);
      for (const [rows, first] of iterators) {
        let count = first;
        for (let row = await rows.next(); !row.done; row = await rows.next()) expect(row.value.number).to.equal(++count);
        expect(count).to.equal(9000);
      }
    });
  });

  it('styles of columns and rows, with dates and gaps', async () => {
    const cols = '<cols><col min="2" max="3" width="9" style="2"/><col min="5" max="5" width="9" style="1"/></cols>';
    const row = (i, attributes, cells) =>
      `<row r="${i}"${attributes}>${cells.map(([letter, more, value]) => `<c r="${letter}${i}"${more}><v>${value}</v></c>`).join('')}</row>`;
    const all = [['A', '', 40000.5], ['B', '', 40001], ['C', ' t="s"', 0], ['D', ' s="2"', 40002], ['E', ' t="str"', 'x'], ['F', ' s="1"', 7]];
    const lists = [all, all.filter((_, i) => i % 2), all.slice(3), [['H', '', 40003]], [['A', '', 1], ['C', ' t="b"', 1], ['D', '', 40004]]];
    const rows = [];
    ['', ' s="1" customFormat="1"', ' s="2" customFormat="1"'].forEach(attributes => lists.forEach(cells => rows.push(row(rows.length + 1, attributes, cells))));
    for (const start of ['', cols]) {
      const buffer = await withXml(sheetWith(rows.join('')).replace('<sheetData>', `${start}<sheetData>`));
      for (const options of [ALL, {...ALL, sharedStrings: 'ignore'}, {...ALL, styles: 'ignore'}]) {
        const {error} = await same(buffer, options);
        if (error) throw error;
      }
    }
  });

  describe('the iterator of the rows', () => {
    const iteratorOf = async work => {
      const rows = Array.from({length: 3000}, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`);
      let result;
      for await (const ws of new WorkbookReader(toFile(await withXml(sheetWith(rows.join('')))), {})) result = await work(ws[Symbol.asyncIterator]());
      return result;
    };
    const END = {value: undefined, done: true};

    it('gives the rows in order to who does not wait for them', () =>
      iteratorOf(async rows => {
        const list = await Promise.all(Array.from({length: 3005}, () => rows.next()));
        expect(list.slice(0, 3000).map(({value}) => value.number)).to.deep.equal(Array.from({length: 3000}, (_, i) => i + 1));
        expect(list.slice(3000)).to.deep.equal(Array(5).fill(END));
        expect(rows[Symbol.asyncIterator]()).to.equal(rows);
      }));

    it('ends with return, also when a row is on its way', () =>
      iteratorOf(async rows => {
        const [first, end, after] = await Promise.all([rows.next(), rows.return('x'), rows.next()]);
        expect(first.value.number).to.equal(1);
        expect(end).to.deep.equal({value: 'x', done: true});
        expect(after).to.deep.equal(END);
        expect(await rows.next()).to.deep.equal(END);
      }));

    it('ends with throw', () =>
      iteratorOf(async rows => {
        await rows.next();
        const error = await rows.throw(new Error('mine')).catch(e => e);
        expect(error.message).to.equal('mine');
        expect(await rows.next()).to.deep.equal(END);
      }));

    it('gives an error once, and then the end', async () => {
      const xml = sheetWith('<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"></v></c></row>');
      let rows;
      const read = async () => {
        for await (const ws of new WorkbookReader(toFile(await withXml(xml)), {})) {
          rows = ws[Symbol.asyncIterator]();
          for (let row = await rows.next(); !row.done; row = await rows.next()) expect(row.value.number).to.equal(1);
        }
      };
      expect(!!(await read().catch(e => e))).to.equal(true);
      expect(await rows.next()).to.deep.equal(END);
    });
  });

  it('small parts that unpack to a lot, or are damaged', async () => {
    // less than 32 KB in the zip, but more than 1 MB of XML
    const text = 'a'.repeat(3e6);
    const {error, list} = await same(await withXml(sheetWith('<row r="1"><c r="A1" t="s"><v>0</v></c></row>'), {strings: `<sst ${MAIN}><si><t>${text}</t></si></sst>`}));
    if (error) throw error;
    expect(list.some(event => event.includes(text))).to.equal(true);

    const good = await withXml();
    const name = 'xl/styles.xml';
    // the local header: its name comes after 30 bytes, and then the data
    const start = good.indexOf(name) + name.length;
    const bad = Buffer.from(good);
    bad.fill(0xff, start, start + 20);
    for (const input of [toFile(bad), inPieces(bad, 777)]) expect(!!(await eventsOf(WorkbookReader, input)).error).to.equal(true);
  });

  it('the stream of the user comes to its end', async () => {
    const buffer = await long();
    const readAll = async input => {
      let count = 0;
      for await (const ws of new WorkbookReader(input, {})) {
        for await (const row of ws) count = row.number;
      }
      expect(count).to.equal(60000);
    };

    let isSent = false;
    const slow = new Readable({
      read() {
        if (isSent) setTimeout(() => this.push(null), 50);
        else this.push(buffer);
        isSent = true;
      },
    });
    const end = new Promise(resolve => slow.on('end', resolve));
    await readAll(slow);
    await end;

    const file = fs.createReadStream(toFile(buffer));
    const close = new Promise(resolve => file.on('close', resolve));
    await readAll(file);
    await close;
  });

  it('events, with sheets that nobody waits for', async () => {
    const reader = new WorkbookReader(toFile(await long()), {worksheets: 'emit', sharedStrings: 'cache', hyperlinks: 'emit'});
    let rows = 0;
    reader.on('worksheet', ws => ws.on('row', () => rows++));
    await new Promise((resolve, reject) => {
      reader.on('finished', resolve);
      reader.on('error', reject);
      reader.read();
    });
    expect(rows).to.equal(60000);
  });

  it('one byte at a time', async () => {
    for (const options of [{stream: true}, {compression: 'STORE', stream: true, order: 'sheet first'}, {compression: 'STORE', stream: true}, {order: 'sheet first'}]) {
      const buffer = await withXml(sheetWith(`<row r="1" s="1">${CELLS.formulas}</row><row r="2">${CELLS.entities.replace(/1"/g, '2"')}</row>`), options);
      const expected = await eventsOf(OriginalReader, inPieces(buffer, 1e6));
      if (expected.error) throw expected.error;
      expectSame(await eventsOf(WorkbookReader, inPieces(buffer, 1)), expected);
    }
  });

  it('files of WorkbookWriter', async () => {
    for (const useSharedStrings of [true, false]) {
      const out = new StreamBuf();
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream: out, useStyles: true, useSharedStrings});
      const ws = wb.addWorksheet('a');
      for (let i = 0; i < 9000; i++) {
        const row = ws.addRow([i, `text ${i % 100} é`, new Date(1.6e12 + i * 864e5), i % 2 === 0, {formula: 'A1', result: i}]);
        if (i % 100 === 0) row.font = {bold: true};
        row.commit();
      }
      await wb.commit();
      const {error} = await same(out.read());
      if (error) throw error;
    }
  });

  describe('a small file that gets very big', () => {
    const before = process.env.OXCEL_MAX_UNPACKED_MB;
    const setLimit = value => {
      if (value === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
      else process.env.OXCEL_MAX_UNPACKED_MB = value;
    };
    beforeEach(() => setLimit('4'));
    afterEach(() => setLimit(before));

    const MANY = 40e6; // more than what an engine keeps, too
    const start = `<worksheet ${MAIN}><sheetData><row r="1">`;
    const bombs = {
      'a text': {sheet: `${start}<c r="A1" t="str"><v>${'a'.repeat(MANY)}`},
      'cells without the end of the row': {sheet: start + '<c r="A1"/>'.repeat(MANY / 11)},
      'a tag': {sheet: `${start}<c r="${'a'.repeat(MANY)}`},
      'nothing before the rows': {sheet: `<worksheet ${MAIN}>${'a'.repeat(MANY)}`},
      'a shared string': {strings: `<sst ${MAIN}><si><t>${'a'.repeat(MANY)}`},
    };
    Object.keys(bombs).forEach(name => {
      it(name, async () => {
        const {sheet = sheetWith(''), strings} = bombs[name];
        const buffer = await withXml(sheet, {strings});
        expect(buffer.length).to.be.below(1e6);
        for (const input of [toFile(buffer), Readable.from([buffer], {objectMode: false})]) {
          const {error} = await eventsOf(WorkbookReader, input);
          expect(error && error.message).to.match(/OXCEL_MAX_UNPACKED_MB/);
        }
      });
    });

    it('but not many rows, or a long row', async () => {
      const many = Array.from({length: 150000}, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`);
      expect((await eventsOf(WorkbookReader, toFile(await withXml(sheetWith(many.join('')))))).list.length).to.be.above(150000);
      setLimit('64');
      const row = `<row r="1">${`<c r="A1" t="str"><v>${'a'.repeat(30000)}</v></c>`.repeat(1200)}</row><row r="2"><c r="A2"><v>1</v></c></row>`;
      const {list, error} = await eventsOf(WorkbookReader, toFile(await withXml(sheetWith(row))));
      if (error) throw error;
      expect(list.filter(event => event.startsWith('["row"')).length).to.equal(2);
    });
  });

  it('more long texts than one string can have', async () => {
    const out = new StreamBuf();
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream: out});
    const ws = wb.addWorksheet('a');
    const text = 'x'.repeat(32000);
    for (let i = 0; i < 600; i++) ws.addRow(Array.from({length: 30}, (_, c) => i + c + text)).commit();
    await wb.commit();
    let count = 0;
    for await (const sheet of new WorkbookReader(out, {})) {
      for await (const row of sheet) {
        expect(row.getCell(30).value.length).to.equal(`${count + 29}`.length + 32000);
        count++;
      }
    }
    expect(count).to.equal(600);
  });

  it('reads from a StreamBuf', async () => {
    const buffer = await withXml();
    const input = new StreamBuf();
    input.write(buffer);
    input.end();
    expectSame(await eventsOf(WorkbookReader, input), await eventsOf(OriginalReader, inPieces(buffer, 1e6)));
  });

  it('a slow reader does not get all of the file at once', async () => {
    const buffer = await long();
    let sent = 0;
    const input = new Readable({
      read() {
        const chunk = buffer.subarray(sent, sent + 1000);
        sent += chunk.length;
        this.push(chunk.length ? chunk : null);
      },
    });
    for await (const ws of new WorkbookReader(input, {})) {
      for await (const row of ws) {
        if (row.number === 1) {
          await new Promise(resolve => setTimeout(resolve, 100));
          expect(sent).to.be.below(buffer.length);
        }
      }
    }
  });

  describe('errors', () => {
    const failure = input => eventsOf(WorkbookReader, input).then(({error}) => error);

    it('of the input', async () => {
      const {code} = await failure(path.join(dir, 'missing.xlsx'));
      expect(code).to.equal('ENOENT');
      const broken = new PassThrough();
      broken.write((await withXml()).subarray(0, 100));
      setTimeout(() => broken.destroy(new Error('lost')), 10);
      expect((await failure(broken)).message).to.equal('lost');
      const closed = new PassThrough();
      closed.write((await withXml()).subarray(0, 100));
      setTimeout(() => closed.destroy(), 10);
      expect((await failure(closed)).message).to.match(/closed|premature/i);
    });

    it('of an input that was closed before', async () => {
      const closed = new PassThrough();
      closed.destroy();
      await new Promise(resolve => setTimeout(resolve, 10));
      expect((await failure(closed)).message).to.match(/closed/);
      const used = inPieces(await withXml(), 1000);
      for await (const chunk of used) expect(chunk.length).to.be.above(0);
      expect((await failure(used)).message).to.equal('FILE_ENDED');
      const broken = new PassThrough();
      broken.on('error', () => {});
      broken.destroy(new Error('lost'));
      await new Promise(resolve => setTimeout(resolve, 10));
      expect(!!(await failure(broken))).to.equal(true);
    });

    it('of a file that is not a zip, or only a part of one', async () => {
      expect((await failure(toFile('hello, this is no zip'))).message).to.equal('invalid signature: 0x6c6c6568');
      expect((await failure(toFile(''))).message).to.equal('FILE_ENDED');
      const buffer = await long();
      for (const size of [10, 100, 2000, buffer.length >> 1, buffer.length - 10]) {
        for (const input of [toFile(buffer.subarray(0, size)), inPieces(buffer.subarray(0, size), 999)]) {
          expect(!!(await failure(input)), `${size} bytes`).to.equal(true);
        }
      }
    });
  });

  it('files that are broken at any place give an error or the same', async () => {
    const good = await withXml(
      sheetWith(Array.from({length: 40}, (_, i) => `<row r="${i + 1}">${CELLS.formulas.replace(/([A-L])1"/g, `$1${i + 1}"`)}</row>`).join('')),
      {compression: 'STORE'}
    );
    const from = good.indexOf('<sheetData>');
    const r = random(5);
    for (let k = 0; k < (+process.env.OXCEL_SEEDS || 150); k++) {
      const buffer = Buffer.from(good);
      const at = from + Math.floor(r() * 9000);
      buffer[at] = '<>&"/ =x1\n'.charCodeAt(Math.floor(r() * 10));
      const expected = await eventsOf(OriginalReader, inPieces(buffer, 1e6));
      const actual = await eventsOf(WorkbookReader, toFile(buffer));
      if (!!actual.error !== !!expected.error) {
        const cause = actual.error || expected.error;
        throw new Error(`place ${at}: ${cause.message}: ${buffer.toString('latin1', at - 60, at + 60)}`);
      }
      if (!expected.error) expectSame(actual, expected);
    }
  });

  it('a descriptor with sizes of 8 bytes, or without a signature', async () => {
    const xml = Buffer.from('<Types/>');
    const data = zlib.deflateRawSync(xml);
    const rest = await withXml();
    const u32 = n => {
      const bytes = Buffer.alloc(4);
      bytes.writeUInt32LE(n);
      return bytes;
    };
    const head = Buffer.alloc(30);
    head.write('PK\x03\x04', 'latin1');
    head.writeUInt16LE(8, 6);
    head.writeUInt16LE(8, 8);
    head.writeUInt16LE(5, 26);
    const expected = await eventsOf(WorkbookReader, toFile(rest));
    for (const descriptor of [
      [Buffer.from('PK\x07\x08'), u32(0), u32(data.length), u32(xml.length)],
      [Buffer.from('PK\x07\x08'), u32(0), u32(data.length), u32(0), u32(xml.length), u32(0)],
      [u32(1), u32(data.length), u32(xml.length)],
      [u32(1), u32(data.length), u32(0), u32(xml.length), u32(0)],
    ]) {
      const buffer = Buffer.concat([head, Buffer.from('a.xml'), data, ...descriptor, rest]);
      expectSame(await eventsOf(WorkbookReader, inPieces(buffer, 50)), expected);
      expectSame(await eventsOf(WorkbookReader, toFile(buffer)), expected);
    }
  });
});
