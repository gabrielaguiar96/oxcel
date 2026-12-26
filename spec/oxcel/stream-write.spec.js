// WorkbookWriter against the original ExcelJS: the same calls must give the same files.
const fs = require('fs');
const os = require('os');
const path = require('path');
const {PassThrough, Writable} = require('stream');
const zlib = require('zlib');
const Original = require('exceljs-original');
const {parts, expectSameParts} = require('./oracle');
const {random} = require('./random-sheet');

const ExcelJS = verquire('exceljs');

const DATE = new Date(1.6e12);
const PIXEL =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const collect = stream =>
  new Promise((resolve, reject) => {
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk));
    stream.on('end', () => resolve(Buffer.concat(chunks)));
    stream.on('error', reject);
  });

// ExcelJS writes one rich text for all. This makes it write each one
const fixRichText = strings => {
  const add = strings.add.bind(strings);
  const seen = new Map();
  strings.add = value => {
    if (!value.richText) return add(value);
    const json = JSON.stringify(value);
    if (!seen.has(json)) {
      seen.set(json, strings._values.length);
      strings._values.push(value);
    }
    return seen.get(json);
  };
};

// `work` fills a workbook. Gives the file
const write = async (lib, options, work) => {
  const stream = new PassThrough();
  const done = collect(stream);
  // archiver puts more into them
  if (options.zip) options = {...options, zip: JSON.parse(JSON.stringify(options.zip))};
  const wb = new lib.stream.xlsx.WorkbookWriter({created: DATE, modified: DATE, stream, ...options});
  if (lib === Original) fixRichText(wb.sharedStrings);
  const result = await work(wb, lib);
  try {
    await wb.commit();
  } catch (error) {
    return {error: error.message, result};
  }
  return {buffer: await done, result};
};

// new ids of conditional formats are random
const withoutIds = files => {
  Object.keys(files).forEach(name => {
    if (/sheet\d+\.xml$/.test(name)) {
      files[name] = Buffer.from(
        files[name].toString().replace(/\{[0-9A-F]{8}(-[0-9A-F]{4}){3}-[0-9A-F]{12}\}/gi, '{id}')
      );
    }
  });
  return files;
};

// Faults of ExcelJS with their own tests in stream-write-fixes.spec.js:
// - All shared formulas have the number 0, and a clone may have no master in the file. This leaves
//   out the numbers, and the text that takes the place of such a clone
// - What a conditional format has in the extensions of the sheet is not there, nor its id
const withoutFaults = (actual, expected) => {
  Object.keys(expected).forEach(name => {
    if (!/sheet\d+\.xml$/.test(name) || !actual[name]) return;
    let a = actual[name].toString();
    let b = expected[name].toString();
    const clones = new Set((b.match(/<c r="\w+"[^>]*><f t="shared" si="\d+"\/>/g) || []).map(text => /r="(\w+)"/.exec(text)[1]));
    if (clones.size) {
      a = a.replace(/(<c r="(\w+)"[^>]*>)<f>[^<]*<\/f>/g, (all, cell, address) => (clones.has(address) ? `${cell}<f t="shared" si=""/>` : all));
    }
    [a, b] = [a, b].map(xml => xml.replace(/(<f t="shared"[^>]* si=")\d*"/g, '$1"'));
    if (b.includes('<x14:id/>')) {
      b = b.replace(/<x14:id\/>/g, '<x14:id>{id}</x14:id>');
      a = a.replace(/<extLst><ext [^>]*><x14:conditionalFormattings>[^]*<\/extLst>(?=<\/worksheet>)/, '');
    }
    actual[name] = Buffer.from(a);
    expected[name] = Buffer.from(b);
  });
};

const same = async (options, work) => {
  const expected = await write(Original, options, work);
  const actual = await write(ExcelJS, options, work);
  expect(JSON.stringify(actual.result)).to.equal(JSON.stringify(expected.result));
  expect(actual.error).to.equal(expected.error);
  if (expected.error) return {};
  const files = await parts(actual.buffer);
  const others = await parts(expected.buffer);
  withoutFaults(withoutIds(files), withoutIds(others));
  expectSameParts(files, others);
  return {files, actual, expected};
};

const ways = [];
[false, true].forEach(useStyles =>
  [false, true].forEach(useSharedStrings => ways.push({useStyles, useSharedStrings}))
);
const name = ({useStyles, useSharedStrings}) =>
  `${useStyles ? 'with' : 'without'} styles, ${useSharedStrings ? 'with' : 'without'} shared strings`;

const attempt = work => {
  try {
    work();
    return undefined;
  } catch (error) {
    return error.message;
  }
};

// random calls, the same for both libraries: a list of functions of a sheet
const randomCalls = (seed, n) => {
  const r = random(seed);
  const int = max => Math.floor(r() * max);
  const shared = [{font: {bold: true}}, {numFmt: '0.00', alignment: {wrapText: true}}];
  const value = at =>
    [
      () => int(1000) / 4,
      () => `text ${int(9)}`,
      () => ` <&> "${int(3)}'\n `,
      () => 'João 😀 \u0001',
      () => r() > 0.5,
      () => null,
      () => undefined,
      () => '',
      () => -0,
      () => new Date(1.6e12 + int(1e9)),
      () => ({formula: `A${1 + int(9)}+1`, result: int(9)}),
      () => ({formula: 'A1&"<"', result: '<x>'}),
      () => ({formula: 'NOW()', result: new Date(1.6e12)}),
      () => ({formula: 'B1'}),
      () => ({formula: 'B1>2', result: r() > 0.5}),
      () => ({formula: '1/0', result: {error: '#DIV/0!'}}),
      () => ({formula: 'C1:D1', result: 5, shareType: 'array', ref: `C${at}:D${at}`}),
      () => ({formula: 'A1*2', result: 5, shareType: 'shared', ref: `C${at}:D${at}`}),
      // often the master is not there, and that is an error: not in all the sheets
      () => (seed % 4 ? 1 : {sharedFormula: `${'ABCDEF'[int(6)]}${Math.max(1, at - int(3))}`, result: int(9)}),
      () => ({text: 'link', hyperlink: `http://example.com/${int(5)}?a=1&b=2`}),
      () => ({richText: [{text: `a${int(3)}`}, {font: {bold: true}, text: 'b'}]}),
      () => ({error: '#N/A'}),
      () => ({some: 'json'}),
    ][int(23)]();
  const kinds = [
    at => {
      const values = Array.from({length: 1 + int(6)}, () => value(at));
      return ws => ws.addRow(values).number;
    },
    at => {
      const [c, v] = [1 + int(6), value(at)];
      return ws => (ws.getCell(at, c).value = v);
    },
    at => {
      const [c, note] = [1 + int(6), r() > 0.5 ? 'note <1>' : {texts: [{text: 'rich', font: {bold: true}}]}];
      // ExcelJS loses the notes of a row without values. See notes.spec.js
      return ws => {
        const cell = ws.getCell(at, c);
        if (cell.value === null) cell.value = 0;
        cell.note = note;
      };
    },
    at => {
      const [c, style] = [1 + int(6), shared[int(2)]];
      return ws => (ws.getCell(at, c).style = style);
    },
    at => {
      const c = 1 + int(6);
      return ws => (ws.getCell(at, c).font = {italic: true, size: 9 + (c % 3)});
    },
    at => {
      const c = 1 + int(6);
      return ws => (ws.getCell(at, c).numFmt = 'dd/mm/yyyy');
    },
    // the same object as before, with something else in it
    () => {
      const [i, size] = [int(2), 8 + int(5)];
      return () => (shared[i].font = {size});
    },
    at => {
      const height = 10 + int(3) * 10;
      return ws => (ws.getRow(at).height = height);
    },
    // with a height: ExcelJS forgets a row that has no more than this
    at => ws => Object.assign(ws.getRow(at), {hidden: true, height: 12}).number,
    at => {
      const level = int(3);
      return ws => Object.assign(ws.getRow(at), {outlineLevel: level, height: 13}).number;
    },
    at => {
      const font = {bold: true, name: ['Arial', 'Calibri'][int(2)]};
      return ws => (ws.getRow(at).font = font);
    },
    at => {
      const [c, h, w] = [1 + int(6), int(2), int(3)];
      return ws => ws.mergeCells(at, c, at + h, c + w);
    },
    () => {
      const [c, numFmt] = [1 + int(6), ['0.00', '0%'][int(2)]];
      return ws => (ws.getColumn(c).numFmt = numFmt);
    },
    () => ws => (ws.useSharedStrings = !ws.useSharedStrings),
    at => {
      const row = at + int(2);
      return ws => ws.getRow(row).commit();
    },
    at => ws => ws.getRow(at).commit(),
    at => ws => ws.getRow(at).eachCell({includeEmpty: true}, cell => [cell.master === cell && cell.text, cell.style]),
  ];
  let at = 1;
  return Array.from({length: n}, () => {
    if (r() < 0.3) at++;
    return kinds[int(kinds.length)](at);
  });
};

describe('WorkbookWriter, the same as ExcelJS', function() {
  this.timeout(60000);

  ways.forEach(options => {
    it(`random calls, ${name(options)}`, async () => {
      for (let seed = 1; seed <= (+process.env.OXCEL_SEEDS || 60); seed++) {
        const work = wb => {
          // the calls change some of their objects
          const calls = [randomCalls(seed, 60), randomCalls(seed + 1000, 40)];
          const sheets = [wb.addWorksheet('one'), wb.addWorksheet('two')];
          if (seed % 3 === 0) {
            sheets[0].columns = [{key: 'a', header: 'A', width: 12}, {key: 'b', style: {numFmt: '0%'}}, {key: 'c', hidden: true}];
          }
          const errors = [];
          for (let i = 0; i < 60; i++) {
            sheets.forEach((ws, k) => {
              if (calls[k][i]) errors.push(attempt(() => calls[k][i](ws)));
            });
          }
          if (seed % 2) errors.push(attempt(() => sheets[1].commit()));
          errors.push(attempt(() => sheets[0].commit()));
          return errors;
        };
        try {
          await same(options, work);
        } catch (error) {
          error.message = `seed ${seed}: ${error.message}`;
          throw error;
        }
      }
    });

    it(`a long table, ${name(options)}`, async () => {
      const {files} = await same(options, async wb => {
        const ws = wb.addWorksheet('data', {views: [{state: 'frozen', ySplit: 1}]});
        ws.columns = [{header: 'n', key: 'n', width: 8}, {header: 'date', key: 'd', style: {numFmt: 'dd/mm/yyyy'}}, {header: 's', key: 's'}];
        for (let i = 0; i < 12000; i++) {
          const row = ws.addRow({n: i / 4, d: new Date(1.6e12 + i * 1e7), s: i % 3 ? `text ${i % 700}` : `João & ${i}`});
          row.getCell(4).value = i % 2 === 0;
          row.getCell(5).value = i % 100 ? 'the same text' : {formula: 'A1', result: i};
          if (i % 1000 === 0) row.getCell(6).value = {text: `link ${i}`, hyperlink: 'http://example.com'};
          if (i % 7 === 0) row.font = {bold: true};
          row.commit();
          if (i % 3000 === 0) await new Promise(setImmediate);
        }
        ws.autoFilter = 'A1:C1';
        ws.commit();
      });
      expect(files['xl/worksheets/sheet1.xml'].length).to.be.above(1e6);
    });
  });

  it('all that comes before and after the rows', async () => {
    await same({useStyles: true, creator: 'me', lastPrinted: DATE}, async wb => {
      const image = wb.addImage({buffer: Buffer.from(PIXEL, 'base64'), extension: 'png'});
      const ws = wb.addWorksheet('a', {
        properties: {tabColor: {argb: 'FF00FF00'}, defaultRowHeight: 20, defaultColWidth: 9},
        pageSetup: {fitToWidth: 1, orientation: 'landscape'},
        headerFooter: {oddHeader: 'x & y'},
        state: 'hidden',
      });
      ws.addBackgroundImage(image);
      ws.addRow([1, 2]).addPageBreak();
      ws.getCell('B2').dataValidation = {type: 'list', formulae: ['"a,b"']};
      ws.addConditionalFormatting({
        ref: 'A1:A5',
        rules: [
          // the bars of ExcelJS are not complete here: see formatting.spec.js
          {type: 'colorScale', cfvo: [{type: 'min'}, {type: 'max'}], color: [{argb: 'FFFF0000'}, {argb: 'FF00FF00'}]},
          {type: 'expression', formulae: ['A1>1'], style: {font: {bold: true}}},
        ],
      });
      await ws.protect('secret', {spinCount: 10});
      ws.sheetProtection.saltValue = 'c2FsdA==';
      ws.sheetProtection.hashValue = 'aGFzaA==';
      wb.addWorksheet('without rows').columns = [{width: 30}];
      wb.addWorksheet('last');
      wb.definedNames.add('a!$A$1', 'first');
      wb.views = [{activeTab: 1}];
    });
  });

  it('images from a file, a buffer and base64', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-'));
    const filename = path.join(dir, 'image.png');
    fs.writeFileSync(filename, Buffer.from(PIXEL, 'base64'));
    const work = images => wb => {
      images.forEach(image => wb.addImage({extension: 'png', ...image}));
      wb.addWorksheet('a').addRow([1]);
    };
    const files = await Promise.all(
      [Original, ExcelJS].map(async lib => parts((await write(lib, {}, work([{filename}]))).buffer))
    );
    // the original puts it wherever it is when the file is there
    files.forEach(list => {
      const image = 'xl/media/image0.png';
      const content = list[image];
      delete list[image];
      list[image] = content;
    });
    expectSameParts(files[1], files[0]);
    await same({}, work([{buffer: Buffer.from(PIXEL, 'base64')}, {base64: `data:image/png;base64,${PIXEL}`}]));
    // the original says nothing about it
    await same({}, work([{filename: path.join(dir, 'missing.png')}]));
  });

  [
    {comment: 'olá'},
    {store: true},
    {level: 0},
    {zlib: {level: 0}},
    {zlib: {level: 0}, forceZip64: true},
    {zlib: {level: 1}},
    {zlib: {level: 9}},
    {zlib: {level: 6, memLevel: 4}},
    {level: 3},
    {forceZip64: true, forceLocalTime: true},
  ].forEach(zip => {
    it(`zip options ${JSON.stringify(zip)}`, async () => {
      const {actual, expected} = await same({zip, useSharedStrings: true}, wb => {
        const ws = wb.addWorksheet('a');
        for (let i = 0; i < 3000; i++) ws.addRow([i, `text ${i}`, 'text']).commit();
      });
      // the method of the first file, and the end of the file with the comment
      const look = ({buffer}) => [buffer.readUInt16LE(8), buffer.lastIndexOf('PK\x05\x06') + 22 - buffer.length];
      expect(look(actual)).to.deep.equal(look(expected));
      expect(actual.buffer.includes('PK\x06\x06')).to.equal(expected.buffer.includes('PK\x06\x06'));
      // the zlib of Bun on Linux makes smaller files than the others
      const most = process.versions.bun && process.platform === 'linux' ? 1.3 : 1.05;
      expect(actual.buffer.length).to.be.below(expected.buffer.length * most);
    });
  });

  it('writes to a file, to memory and to a slow stream', async () => {
    const fill = wb => {
      const ws = wb.addWorksheet('a');
      for (let i = 0; i < 20000; i++) ws.addRow([i * 1.1, `text ${i}`]).commit();
    };
    const {buffer} = await write(Original, {}, fill);
    const expected = await parts(buffer);

    const filename = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-')), 'a.xlsx');
    const options = {created: DATE, modified: DATE};
    const toFile = new ExcelJS.stream.xlsx.WorkbookWriter({...options, filename});
    fill(toFile);
    await toFile.commit();
    expectSameParts(await parts(fs.readFileSync(filename)), expected);

    const inMemory = new ExcelJS.stream.xlsx.WorkbookWriter(options);
    fill(inMemory);
    await inMemory.commit();
    expectSameParts(await parts(inMemory.stream.read()), expected);

    const chunks = [];
    const slow = new Writable({
      highWaterMark: 1000,
      write(chunk, encoding, callback) {
        chunks.push(chunk);
        setTimeout(callback, 1);
      },
    });
    const toSlow = new ExcelJS.stream.xlsx.WorkbookWriter({...options, stream: slow});
    fill(toSlow);
    await toSlow.commit();
    expectSameParts(await parts(Buffer.concat(chunks)), expected);
  });

  it('more rows without a style than the list of them has room for', async () => {
    const MANY = 100010;
    await same({useStyles: true}, wb => {
      const ws = wb.addWorksheet('a');
      for (let i = 1; i <= MANY; i++) {
        const row = ws.getRow(i);
        row.getCell(1).value = i < MANY - 5 ? i : DATE;
        row.commit();
      }
    });
  });

  it('wide rows, then many with one cell, then wide ones again', async () => {
    await same({}, wb => {
      const ws = wb.addWorksheet('a');
      const add = (count, width) => {
        for (let i = 0; i < count; i++) ws.addRow(Array.from({length: width}, (_, c) => i * c)).commit();
      };
      add(600, 20);
      add(30000, 1);
      add(10, 9000);
      add(3000, 3);
    });
  });

  it('commit fails if the output does', async () => {
    const stream = new Writable({
      write(chunk, encoding, callback) {
        callback(new Error('disk full'));
      },
    });
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    wb.addWorksheet('a').addRow([1]);
    const error = await wb.commit().then(() => null, e => e);
    expect(error.message).to.equal('disk full');
  });

  it('gives files that any inflater can read', async () => {
    // each sheet is many pieces of deflate, one after the other
    const {buffer} = await write(ExcelJS, {}, wb => {
      const ws = wb.addWorksheet('a');
      for (let i = 0; i < 30000; i++) ws.addRow([i, 'x', i / 3]).commit();
    });
    const files = await parts(buffer);
    const at = buffer.indexOf('xl/worksheets/sheet1.xml');
    const start = at + 'xl/worksheets/sheet1.xml'.length;
    const xml = zlib.inflateRawSync(buffer.subarray(start));
    expect(xml.equals(files['xl/worksheets/sheet1.xml'])).to.equal(true);
  });
});
