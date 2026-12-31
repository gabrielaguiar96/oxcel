// The files must have the same parts as the files of the original ExcelJS, byte for byte.
const {PassThrough} = require('stream');
const fs = require('fs');
const os = require('os');
const path = require('path');
const Original = require('exceljs-original');
const {operations, apply} = require('./random-sheet');
const {parts, expectSameParts, corpus, forget} = require('./oracle');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');

const IMAGE = path.join(__dirname, '../integration/data/image.png');

const everything = (lib, {date1904, conditional = true} = {}) => {
  const wb = new lib.Workbook();
  wb.created = wb.modified = new Date(1.6e12);
  wb.creator = 'me <&>';
  if (date1904) wb.properties.date1904 = true;

  const ws = wb.addWorksheet('Tudo & "mais"', {views: [{state: 'frozen', ySplit: 1}]});
  ws.columns = [
    {header: 'Número', key: 'n', width: 12, style: {numFmt: '#,##0.00'}},
    {header: 'Texto', key: 't', style: {font: {bold: true}}},
    {header: 'Data', key: 'd'},
    {header: 'Lógico', key: 'b', hidden: true},
  ];
  const numbers = [0, -0, 1, -1.5, 0.1 + 0.2, 1e21, 1e-7, 123456789012345680000, 2 ** 53, 1 / 3, 5e-324, NaN, Infinity];
  numbers.forEach((n, i) => {
    ws.addRow({n, t: `linha ${i % 3}`, d: new Date(1.5e12 + i * 86400000 + i), b: i % 2 === 0});
  });
  const strings = ['', ' a ', 'a\nb', 'a\r\nb', 'a\tb', '<a href="x">&amp;\'</a>', 'a\0b', '\x01\x1f\x7f', 'ação', '😀', '\ud800', '\udc00', '\u00a0x', '\ufeff', '\u0085', '_x0041_', '</t>', ']]>', 'toString', '__proto__', '5'];
  strings.forEach(s => ws.addRow([1, s, s]));
  ws.addRow([new Date(NaN)]);
  ws.addRow([null, null, 'depois de vazio']);
  ws.addRow([]);
  ws.addRow([, , , 'só a quarta']); // eslint-disable-line no-sparse-arrays
  ws.addRow([{formula: 'A2+1', result: 1}, {formula: 'B2&"<"', result: 'x<y'}, {formula: 'NOW()', result: new Date(1.6e12)}, {formula: 'TRUE()', result: true}]);
  ws.addRow([{formula: '1/0', result: {error: '#DIV/0!'}}, {formula: 'A1'}, {error: '#N/A'}, {json: [1]}]);
  ws.addRow([{text: 'site', hyperlink: 'http://a.b/?c&d', tooltip: 'dica'}, {text: '5', hyperlink: 'http://n'}, {richText: [{text: 'a '}, {font: {bold: true}, text: '<b>'}]}, {richText: [{text: 'a '}, {font: {bold: true}, text: '<b>'}]}]);
  ws.fillFormula('F2:G6', 'A2*2', (r, c) => r * c);
  ws.fillFormula('H2:H4', 'A2:A4*2', [1, 2, 3], 'array');
  ws.getCell('J5').value = {sharedFormula: 'A35', result: 3};
  ws.getCell('J5').value = null;

  ws.getCell('B2').note = 'nota';
  ws.getCell('Z1').note = {texts: [{text: 'sem valor'}]};
  ws.getCell('C3').font = {color: {argb: 'FF00FF00'}, size: 14};
  ws.getCell('C3').fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFFFF00'}};
  ws.getCell('AA2').border = {left: {style: 'thin'}};
  ws.getRow(3).height = 30;
  ws.getRow(4).hidden = true;
  ws.getRow(5).outlineLevel = 1;
  ws.getRow(6).font = {italic: true};
  ws.getRow(90).height = 10;
  ws.getRow(91).font = {bold: true};
  ws.mergeCells('J10:L12');
  ws.getCell('J10').value = 'mesclada';
  ws.getCell('J10').alignment = {horizontal: 'center'};
  ws.mergeCells('M1:N1');
  ws.getCell('A2').protection = {locked: false};
  ws.getCell('A2').name = 'nome';
  ws.getCell('A3').dataValidation = {type: 'list', formulae: ['"a,b"']};
  if (conditional) ws.addConditionalFormatting({ref: 'A1:A9', rules: [{type: 'expression', formulae: ['A1>1'], style: {font: {bold: true}}}]});
  ws.autoFilter = 'A1:D1';

  const image = wb.addImage({filename: IMAGE, extension: 'png'});
  wb.addWorksheet('imagem').addImage(image, 'B2:D6');
  const table = wb.addWorksheet('tabela', {properties: {tabColor: {argb: 'FFC0000'}}});
  table.addTable({name: 'T', ref: 'B2', headerRow: true, totalsRow: true, columns: [{name: 'x', totalsRowLabel: 'Total'}, {name: 'y', totalsRowFunction: 'sum'}], rows: [['a', 1], ['b', 2]]});
  wb.addWorksheet('vazia');
  wb.addWorksheet('escondida', {state: 'hidden'}).addRow([ws.getCell('B2').value, 7]);
  return wb;
};

// the names that fit `except` may differ
const compare = async (actual, expected, options, except) => {
  // a file without dates gets the time of the write
  const now = new Date();
  [actual, expected].forEach(wb => {
    wb.created = wb.created || now;
    wb.modified = wb.modified || now;
  });
  const both = [
    await parts(await actual.xlsx.writeBuffer(options)),
    await parts(await expected.xlsx.writeBuffer(options)),
  ];
  if (except) {
    both.forEach(found => Object.keys(found).filter(name => except.test(name)).forEach(name => delete found[name]));
  }
  expectSameParts(...both);
};

describe('writing', function() {
  this.timeout(60000);

  it('gives the same parts for a workbook with everything', async () => {
    await compare(everything(ExcelJS), everything(Original));
    await compare(everything(ExcelJS, {date1904: true}), everything(Original, {date1904: true}));
    // the original fails with conditional formats here
    const plain = {conditional: false};
    await compare(everything(ExcelJS, plain), everything(Original, plain), {useStyles: false});
    await compare(everything(ExcelJS), everything(Original), {zip: {compression: 'STORE'}});
    await compare(everything(ExcelJS), everything(Original), {
      zip: {compression: 'DEFLATE', compressionOptions: {level: 1}},
    });
  });

  it('gives the same parts for an empty workbook', () =>
    compare(...[ExcelJS, Original].map(lib => {
      const wb = new lib.Workbook();
      wb.created = wb.modified = new Date(1.6e12);
      return wb;
    })));

  // the compressor of the sheets works with what it knows about their cells
  it('gives the same parts for many kinds of tables', async () => {
    const random = seed => () => {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      return seed / 2147483648;
    };
    const KINDS = [
      r => Math.floor(r() * 10),
      r => Math.floor(r() * 1e5) / 100,
      r => r() * 10 ** Math.floor(r() * 40 - 20),
      (r, n) => n,
      (r, n) => 1e6 + (n % 7),
      () => 0,
      r => r() > 0.5,
      r => `texto ${Math.floor(r() * 50)}`,
      (r, n) => `só ${n}`,
      r => new Date(1.6e12 + Math.floor(r() * 1e11)),
      () => null,
      r => (r() > 0.2 ? undefined : 5),
      r => ({formula: `A${Math.floor(r() * 99)}`, result: r()}),
      () => ({error: '#N/A'}),
    ];
    const FORMATS = ['0.00', 'dd/mm/yyyy', '#,##0'];
    const build = (lib, seed, nRows, nCols, plain) => {
      const r = random(seed);
      const wb = new lib.Workbook();
      wb.created = wb.modified = new Date(1.6e12);
      const ws = wb.addWorksheet('tabela');
      const kinds = Array.from({length: nCols}, () => KINDS[Math.floor(r() * (plain ? 10 : KINDS.length))]);
      const formats = kinds.map(() => (r() > 0.6 ? FORMATS[Math.floor(r() * 3)] : undefined));
      const mixed = r() > 0.7;
      for (let n = 1; n <= nRows; n++) {
        const row = ws.addRow(kinds.map(kind => (mixed && r() > 0.9 ? KINDS[Math.floor(r() * 10)] : kind)(r, n)));
        formats.forEach((format, i) => {
          if (format && r() > 0.1) row.getCell(i + 1).numFmt = format;
        });
        if (r() > 0.97) row.height = 20;
        if (r() > 0.97) ws.addRow([]);
      }
      return wb;
    };
    const sizes = [[1, 1], [2, 1], [3, 2], [400, 3], [60, 20], [3000, 2], [1500, 12], [40, 700], [3, 9000], [700, 30]];
    for (let seed = 1; seed <= 40; seed++) {
      const args = [seed, ...sizes[seed % sizes.length], seed % 4 > 0];
      try {
        await compare(build(ExcelJS, ...args), build(Original, ...args));
      } catch (e) {
        e.message = `${args}: ${e.message}`;
        throw e;
      }
    }
  });

  // the engine finds the strings that are there more than once, after the first 1024
  it('gives the same shared strings for many kinds of texts', async () => {
    const random = seed => () => {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      return seed / 2147483648;
    };
    // no emoji: in a long file the original breaks some of them (see the test after this one)
    const WORDS = ['ação', 'linha', '<b>', '&', 'x', ' ', '\n', 'Ünï', "'", '"', 'compridíssima', '1', '0'];
    const build = (lib, seed, {nRows, different, words, special, broken}) => {
      const r = random(seed);
      const int = n => Math.floor(r() * n);
      const wb = new lib.Workbook();
      wb.created = wb.modified = new Date(1.6e12);
      const text = () => {
        if (broken && r() < 0.01) return ['a\ud800', 'a\udc00', '\ufffd', 'a\ufffd', '😀'][int(5)];
        const word = random(int(different) + 1);
        return Array.from({length: words}, () => WORDS[Math.floor(word() * WORDS.length)] + Math.floor(word() * 99)).join('');
      };
      for (let k = 0; k < 3; k++) {
        const ws = wb.addWorksheet(`aba ${k}`);
        for (let n = 1; n <= nRows; n++) {
          const row = ws.addRow([text(), n, text(), text(), `só ${k} ${n}`, null, '']);
          if (special && r() < special) {
            const cell = row.getCell(1 + int(6));
            cell.value = [
              {richText: [{text: text()}, {font: {bold: true}, text: 'b'}]},
              {richText: [{text: 'sempre'}]},
              {text: text(), hyperlink: 'http://a.b/'},
              {formula: 'A1', result: text()},
            ][int(4)];
            if (r() < 0.3) cell.note = text();
          }
        }
        if (special) ws.mergeCells(2, 1, 3, 2);
      }
      return wb;
    };
    const cases = [
      {nRows: 1500, different: 3000, words: 2},
      {nRows: 1500, different: 1e9, words: 3},
      {nRows: 900, different: 1500, words: 1, special: 0.01},
      {nRows: 900, different: 2000, words: 2, special: 0.001},
      {nRows: 1200, different: 2500, words: 1, broken: true},
      {nRows: 700, different: 5000, words: 30},
      {nRows: 3, different: 5000, words: 2000},
      {nRows: 40, different: 5, words: 1, special: 0.3, broken: true},
    ];
    for (let seed = 1; seed <= 16; seed++) {
      const args = [seed, cases[seed % cases.length]];
      try {
        await compare(build(ExcelJS, ...args), build(Original, ...args));
      } catch (e) {
        e.message = `${JSON.stringify(args)}: ${e.message}`;
        throw e;
      }
    }
  });

  // what the rows have goes to the engine as one text
  it('gives the same height, level and style to each of many rows', async () => {
    const make = lib => {
      const wb = new lib.Workbook();
      ['a', 'b', 'c'].forEach((name, k) => {
        const ws = wb.addWorksheet(name);
        for (let i = 1; i <= (k ? 12 : 9000); i++) {
          const row = ws.getRow(i);
          row.getCell(1).value = i;
          if (i % 3 === 0) row.height = 10 + (i % 50) / 4;
          // not a height, but it is what ExcelJS writes
          if (i % 1000 === 7) row.height = 'ação 😀';
          if (i % 4 === 0) row.outlineLevel = i % 8;
          if (i % 5 === 0) row.hidden = true;
          if (i % 7 === 0) row.font = {bold: true};
        }
      });
      return wb;
    };
    await compare(make(ExcelJS), make(Original));
  });

  it('gives the same style to a date that has the style object of its row', async () => {
    const build = lib => {
      const wb = new lib.Workbook();
      wb.created = wb.modified = new Date(1.6e12);
      const ws = wb.addWorksheet('a');
      ws.addRow([1]);
      const row = ws.addRow([new Date(1.6e12), new Date(1.6e12)]);
      row.getCell(1).style = row.style;
      const {style} = ws.addRow([new Date(1.6e12)]).getCell(1);
      ws.addRow([5, new Date(1.6e12)]).style = style;
      ws.getCell('B4').style = style;
      return wb;
    };
    await compare(build(ExcelJS), build(Original));
  });

  // JSZip cuts a text into pieces of 16384 characters, and half of an emoji is not UTF-8
  it('keeps each emoji of a long file, which the original does not', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('a');
    const texts = Array.from({length: 5000}, (_, i) => `${'x'.repeat(i % 7)}😀😀😀 ${i}`);
    texts.forEach(text => ws.addRow([text]));
    const xml = (await parts(await wb.xlsx.writeBuffer()))['xl/sharedStrings.xml'].toString();
    expect(xml.match(/<t>[^<]*/g).map(t => t.slice(3))).to.deep.equal(texts);
  });

  it('gives the same parts after random operations', async () => {
    for (let seed = 1000; seed < 1150; seed++) {
      const [actual, expected] = [ExcelJS, Original].map(
        lib => apply(lib, operations(seed, 30)).workbook
      );
      let error;
      try {
        await expected.xlsx.writeBuffer();
      } catch (e) {
        error = e.message;
      }
      try {
        if (error) {
          await actual.xlsx.writeBuffer();
          throw new Error('should fail');
        }
        await compare(actual, expected);
      } catch (e) {
        if (e.message !== error) {
          e.message = `seed ${seed}: ${e.message}`;
          throw e;
        }
      }
    }
  });

  // ExcelJS loses the header, the filters or the buttons of tables, and the formula of a cell with a link
  const DIFFERENT = {
    'formulas.xlsx': /^xl\/(worksheets\/sheet1|sharedStrings)\.xml$/,
    // and how a picture looks
    '1519293514-KRISHNAPATNAM_LINE_UP.xlsx': /^xl\/drawings\//,
    'test-issue-880.xlsx': /^xl\/drawings\/(_rels\/)?drawing/,
    'test-issue-988.xlsx': /^xl\/tables\//,
    'test-issue-1669.xlsx': /^xl\/tables\//,
  };

  corpus().forEach(({name, buffer}) => {
    it(`gives the same parts for ${name}`, async () => {
      const expected = new Original.Workbook();
      try {
        await expected.xlsx.load(buffer);
        await expected.xlsx.writeBuffer();
      } catch (error) {
        return; // the original cannot do it
      }
      const actual = new ExcelJS.Workbook();
      await actual.xlsx.load(buffer);
      // the original loses the default font and the styles with a name. See styles.spec.js
      actual.defaultFont = undefined;
      actual._fileStyles = undefined;
      await compare(forget(actual), expected, undefined, DIFFERENT[name]);
    });
  });

  it('gives the same parts for its own file, with nothing to keep', async () => {
    const buffer = await everything(ExcelJS, {conditional: false}).xlsx.writeBuffer();
    const [actual, expected] = [new ExcelJS.Workbook(), new Original.Workbook()];
    await actual.xlsx.load(buffer);
    await expected.xlsx.load(buffer);
    // ExcelJS does not read the note of a cell that has nothing else
    expected.worksheets[0].getCell('Z1').note = actual.worksheets[0].getCell('Z1').note;
    // and not the tooltip
    const cell = expected.worksheets[0].getCell('A42');
    cell.value = {...cell.value, tooltip: 'dica'};
    await compare(actual, expected);
  });

  it('writes the edits made after the first write', async () => {
    const [actual, expected] = [ExcelJS, Original].map(lib => everything(lib));
    await compare(actual, expected);
    [actual, expected].forEach(wb => {
      const ws = wb.worksheets[0];
      ws.getCell('B2').value = 'editada';
      ws.getColumn(1).numFmt = '0.0';
      ws.addRow([9, 'nova']);
      ws.spliceRows(20, 1, [1, 'x']);
    });
    await compare(actual, expected);
  });

  // With an engine, and when only the original code can do it. One thing is not the same: a change inside
  // of a rich text object during the write is in the file of ExcelJS, and not in ours
  [undefined, {zip: {comment: 'x'}}].forEach(options => {
    it(`takes the content of the time of the call with ${JSON.stringify(options)}`, async () => {
      const {strict} = engines;
      engines.strict = false;
      try {
        const seen = [];
        for (const lib of [ExcelJS, Original]) {
          const wb = new lib.Workbook();
          const ws = wb.addWorksheet('a');
          ws.addRow(['antes', {richText: [{text: 'antes'}]}]);
          const promise = wb.xlsx.writeBuffer(options);
          ws.getCell('A1').value = 'depois';
          ws.getCell('B1').value = 'depois';
          ws.addRow(['depois']);
          wb.addWorksheet('b');
          const copy = new Original.Workbook();
          await copy.xlsx.load(await promise);
          seen.push(copy.worksheets.map(sheet => [sheet.name, sheet.getSheetValues()]));
        }
        expect(seen[0]).to.deep.equal(seen[1]);
      } finally {
        engines.strict = strict;
      }
    });
  });

  // small sheets share the arrays that go to the engine
  it('writes small sheets, empty ones and big ones in one workbook', async () => {
    const fills = [
      () => {},
      ws => ws.addRow(['a', 1, null, true]),
      ws => {
        ws.getCell('C7').value = {formula: 'A1+1', result: 2};
        ws.getRow(7).height = 30;
        ws.getRow(9).height = 12;
      },
      ws => ws.fillFormula('B2:D6', 'A2*2', (r, c) => r * c),
      ws => {
        ws.getCell('A3').value = {formula: 'B3*2', result: 'x<y'};
        ws.getCell('A2').value = 'before';
        ws.getCell('A4').value = {sharedFormula: 'A3', result: 3};
        ws.getCell('A4').font = {bold: true};
        ws.mergeCells('C1:D2');
      },
      ws => ws.addRow([{richText: [{text: 'a '}, {font: {bold: true}, text: 'b'}]}, 'a', 'a\nb', '_x0041_\n']),
      ws => new Array(17).fill(0).forEach((_zero, i) => ws.addRow([`row ${i}`, i])),
      ws => ws.addRow(new Array(129).fill('wide')),
      ws => ws.addRow(new Array(128).fill('less wide')),
    ];
    const make = (lib, last) => {
      const wb = new lib.Workbook();
      wb.created = wb.modified = new Date(1.6e12);
      for (let i = 0; i < 40; i++) fills[(i * 7) % fills.length](wb.addWorksheet(`Sheet ${i}`));
      const ws = wb.addWorksheet('Texts');
      // with so many, it is the engine that looks for the repeated ones
      for (let i = 0; i < 6000; i++) ws.addRow([`text ${i % 5000}`]);
      ws.addRow([last, last]);
      return wb.xlsx.writeBuffer();
    };
    for (const last of ['end', '\ud800']) {
      // eslint-disable-next-line no-await-in-loop
      expectSameParts(await parts(await make(ExcelJS, last)), await parts(await make(Original, last)));
    }
  });

  it('writes the strings that come after the first ones as those', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Strings');
    const marks = ['a & b', '<b>', ' space', 'space ', 'line\nline', '_x0041_', 'ação', '😀', '', 'plain'];
    const values = Array.from({length: 13000}, (_, i) =>
      i % 1000 === 7 ? {richText: [{text: `rich ${i}`}]} : `${marks[i % 10]}${i % 3 ? i : ''}${marks[(i >> 3) % 10]}`
    );
    ws.addRows(values.map(value => [value]));
    const back = new ExcelJS.Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = values.map((_, i) => back.getWorksheet('Strings').getCell(i + 1, 1).value);
    expect(read).to.deep.equal(values);
  });

  it('knows all its shared strings after it joined them for the engine', () => {
    const {StringTable} = verquire('xlsx/fast-write');
    // as in engine/native.js, in two pieces
    const join = list => [list.slice(0, 5), list.slice(5)].filter(({length}) => length).map(some => `${some.join(' ')} `);
    const textOf = i => ['', `text ${i}`, 'ação', `a\ud800${i}`, '😀'][i % 5];
    [0, 1, 4095, 4096, 4097, 8192, 20000].forEach(count => {
      const [joins, keeps] = [new StringTable(1, join), new StringTable(1)];
      [joins, keeps].forEach(table => {
        for (let i = 0; i < count; i++) table.add(i % 1000 === 7 ? {richText: [{text: `rich ${i}`}]} : textOf(i));
      });
      const {list, joined, uniqueCount} = joins;
      expect(list).to.deep.equal(keeps.list);
      expect([joins.count, uniqueCount, joins.rich]).to.deep.equal([keeps.count, keeps.uniqueCount, keeps.rich]);
      if (uniqueCount <= 4096) {
        expect(joined).to.equal(undefined);
        return;
      }
      const {text, more, lengths} = joined;
      expect([text, ...more].join('')).to.equal(`${list.join(' ')} `);
      expect([...lengths]).to.deep.equal(list.map(string => (string || '').length));
      // it is the same if somebody asks again
      expect(joins.joined).to.deep.equal(joined);
    });
  });

  it('ends the stream and gives back the xlsx object', async () => {
    const wb = everything(ExcelJS);
    const stream = new PassThrough();
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk));
    const ended = new Promise(resolve => stream.on('end', resolve));
    expect(await wb.xlsx.write(stream)).to.equal(wb.xlsx);
    await ended;
    expectSameParts(await parts(Buffer.concat(chunks)), await parts(await wb.xlsx.writeBuffer()));
  });

  it('writes a file, and fails like the original for a bad path', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-'));
    const wb = everything(ExcelJS);
    const filename = path.join(dir, 'a.xlsx');
    await wb.xlsx.writeFile(filename);
    expectSameParts(await parts(fs.readFileSync(filename)), await parts(await wb.xlsx.writeBuffer()));
    let error;
    await wb.xlsx.writeFile(path.join(dir, 'no/such/dir.xlsx')).catch(e => {
      error = e;
    });
    expect(error.code).to.equal('ENOENT');
  });
});
