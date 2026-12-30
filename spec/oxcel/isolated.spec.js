/* global AbortController */
// lib/isolated: a file is read in another process, and nothing that is in the file hurts this one
const {spawn, spawnSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const v8 = require('v8');
const X = require('./xls-file');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');
const {load, patch} = require('./files');

const {readRows, listSheets} = ExcelJS;
const isRust = !!engine && engine.name === 'rust';
const ROOT = path.join(__dirname, '../..');
const CHILD = path.join(__dirname, '../utils/isolated-child.js');
const LATE_CHILD = path.join(__dirname, '../utils/late-child.js');
const SHEET = 'xl/worksheets/sheet1.xml';
const MB = 1024 * 1024;
// the engines without Rust need more
const SMALL = {memoryMB: isRust ? 64 : 128};

const folder = () => fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-isolated-'));
const later = ms => new Promise(resolve => setTimeout(resolve, ms));

// {sheet name: {row number: values}}
const all = async (source, options) => {
  const sheets = {};
  let noResult = 0;
  for await (const {sheet, rows, formulasWithoutResult} of readRows(source, options)) {
    if (!sheets[sheet.name]) sheets[sheet.name] = {};
    rows.forEach(({number, values}) => {
      sheets[sheet.name][number] = values;
    });
    noResult += formulasWithoutResult;
  }
  return {sheets, noResult};
};

const errorOf = async (source, options) => {
  try {
    await all(source, options);
  } catch (error) {
    return error;
  }
  throw new Error('there was no error');
};
const codeOf = async (source, options) => {
  const error = await errorOf(source, options);
  return error.code || `${error.name}: ${error.message}`;
};

const fileOf = async rows => {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('one').addRows(rows);
  return Buffer.from(await workbook.xlsx.writeBuffer());
};
const withRows = async xml => patch(await fileOf([[1]]), {[SHEET]: text => text.replace(/<sheetData>.*<\/sheetData>/, () => `<sheetData>${xml}</sheetData>`)});

const isAlive = pid => {
  try {
    return process.kill(pid, 0);
  } catch (error) {
    return false;
  }
};
// True once the process is not there. One that stays would use a core for ever, so it is killed
const ends = async pid => {
  if (!(pid > 0)) throw new Error('There is no process');
  for (let i = 0; i < 500 && isAlive(pid); i++) await later(20);
  if (!isAlive(pid)) return true;
  process.kill(pid, 'SIGKILL');
  return false;
};

// a zip whose entry `bomb` has `size` spaces and may say that it has `says`
const withBomb = async (size, says = size, bomb = 'xl/worksheets/sheet2.xml') => {
  const zip = verquire('engine/zip');
  const others = zip.list(await fileOf([[1]])).filter(({name}) => name !== bomb);
  const own = others.map(({name, method, size: length, data}) => ({name, method, size: length, data: [data], crc: 0}));
  const packed = require('zlib').deflateRawSync(Buffer.alloc(size, 32), {level: 1});
  const bytes = zip.build([...own, {name: bomb, method: 8, crc: 0, size, data: [packed]}]);
  const [real, other] = [size, says].map(n => {
    const word = Buffer.alloc(4);
    word.writeUInt32LE(n);
    return word;
  });
  for (let at = bytes.indexOf(real); at >= 0; at = bytes.indexOf(real, at + 4)) other.copy(bytes, at);
  return bytes;
};

describe('Reading in another process', () => {
  let environment;
  beforeEach(() => {
    environment = {...process.env};
  });
  afterEach(() => {
    Object.keys(process.env).forEach(name => {
      if (!(name in environment)) delete process.env[name];
    });
    Object.assign(process.env, environment);
  });

  describe('has the same values as an ordinary read', () => {
    const DATA = path.join(__dirname, '../integration/data');
    const files = [
      ...fs.readdirSync(DATA).filter(name => /\.xlsx$/.test(name)).map(name => path.join(DATA, name)),
      path.join(__dirname, 'data/formats.xls'),
      ...fs.readdirSync(path.join(__dirname, 'data/xls')).map(name => path.join(__dirname, 'data/xls', name)),
    ];

    // the one difference: here an empty text is a result
    const known = value => {
      if (!value || value.result !== '') return value;
      const {result, ...others} = value;
      return others;
    };
    const compare = async file => {
      let workbook;
      let failure;
      try {
        workbook = await load(fs.readFileSync(file));
      } catch (error) {
        failure = error;
      }
      if (failure) {
        const error = await errorOf(file);
        expect([error.name, error.message]).to.deep.equal(['IsolatedReadError', failure.message]);
        return;
      }
      const wanted = {};
      workbook.eachSheet(sheet => {
        wanted[sheet.name] = {};
        sheet.eachRow((row, number) => {
          wanted[sheet.name][number] = v8.deserialize(v8.serialize(row.values.map(known)));
        });
      });
      if (!workbook.worksheets.length) {
        expect((await errorOf(file)).message).to.match(/^The file has no worksheet/);
        return;
      }
      const {sheets} = await all(file, {memoryMB: 2000, timeoutMs: 60000});
      Object.values(sheets).forEach(rows => {
        Object.keys(rows).forEach(number => {
          rows[number] = rows[number].map(known);
        });
      });
      expect(Object.keys(sheets)).to.deep.equal(Object.keys(wanted));
      Object.keys(wanted).forEach(name => expect(sheets[name], name).to.deep.equal(wanted[name]));
    };

    // the original code needs a lot of time for the biggest one
    files.forEach(file => it(path.basename(file), () => compare(file)).timeout(120000));

    it('a CSV', async () => {
      const file = path.join(DATA, 'test-issue-991.csv');
      const workbook = new ExcelJS.Workbook();
      // the other process always has this one
      process.env.TZ = 'UTC';
      const sheet = await workbook.csv.readFile(file);
      const wanted = {};
      sheet.eachRow((row, number) => {
        wanted[number] = row.values;
      });
      expect((await all(file)).sheets.sheet1).to.deep.equal(wanted);
      expect((await all(fs.readFileSync(file), {format: 'csv'})).sheets.sheet1).to.deep.equal(wanted);
    });
  });

  describe('takes', () => {
    it('a path, a Buffer, a Uint8Array and an ArrayBuffer', async () => {
      const bytes = await fileOf([['a', 1]]);
      const file = path.join(folder(), 'a file with a ; and a $(name).xlsx');
      fs.writeFileSync(file, bytes);
      const copy = new Uint8Array(bytes);
      for (const source of [file, bytes, copy, copy.buffer, path.relative(process.cwd(), file)]) {
        const {sheets} = await all(source, SMALL);
        // eslint-disable-next-line no-sparse-arrays
        expect(sheets).to.deep.equal({one: {1: [, 'a', 1]}});
      }
    });

    it('many rows, in blocks, with sheets that have none', async () => {
      const workbook = new ExcelJS.Workbook();
      workbook.addWorksheet('empty');
      const sheet = workbook.addWorksheet('many', {state: 'hidden'});
      for (let i = 1; i <= 5000; i++) sheet.addRow([i, `text ${i}`]);
      workbook.addWorksheet('last');
      const seen = [];
      let count = 0;
      for await (const {sheet: {name, state}, rows} of readRows(await workbook.xlsx.writeBuffer())) {
        seen.push(`${name} ${state} ${rows.length}`);
        for (const {number, values} of rows) {
          count++;
          expect([number, values[1], values[2]]).to.deep.equal([count, count, `text ${count}`]);
        }
      }
      expect(count).to.equal(5000);
      expect(seen).to.deep.equal(['empty visible 0', ...Array(5).fill('many hidden 1000'), 'last visible 0']);
    });

    it('no option that is wrong', async () => {
      const bytes = await fileOf([[1]]);
      const wrong = [
        {memoryMB: 0},
        {memoryMB: '100'},
        {timeoutMs: -1},
        {maxProcesses: NaN},
        {maxRows: 0},
        {format: 'pdf'},
        {values: 'all'},
        {maxRow: 5},
        {sheets: 'one'},
        {sheets: []},
        {sheets: [0]},
        {format: 'csv', csv: {map: value => value}},
        {format: 'csv', csv: 'a'},
        {csv: {encoding: 'latin1'}},
        {format: 'csv', csv: {parserOptions: {delimeter: ';'}}},
        {format: 'csv', csv: {parserOptions: {delimiter: ';;'}}},
        {format: 'csv', csv: {parserOptions: {encoding: 'latin-9'}}},
        {format: 'csv', csv: {parserOptions: {headers: names => names}}},
      ];
      for (const options of wrong) expect((await errorOf(bytes, options)).name).to.equal('TypeError');
      expect((await errorOf(5)).name).to.equal('TypeError');
      expect((await errorOf(undefined)).name).to.equal('TypeError');
    });
  });

  describe('the sheets', () => {
    const DATA = path.join(__dirname, 'data/xls');
    const listed = async (source, options) => {
      const {sheets, hasMacros} = await listSheets(source, options);
      return [sheets.map(({name, state}) => `${name} ${state}`).join(), hasMacros];
    };
    const three = async () => {
      const workbook = new ExcelJS.Workbook();
      workbook.addWorksheet('a').addRow(['in a']);
      workbook.addWorksheet('b & <c>', {state: 'hidden'}).addRow(['in b']);
      workbook.addWorksheet('d', {state: 'veryHidden'}).addRow(['in d']);
      return Buffer.from(await workbook.xlsx.writeBuffer());
    };
    const old = (kind = 0, others = {}) =>
      X.container({
        Workbook: X.stream({
          sheets: [
            {name: 'a', records: [X.label(0, 0, 'in a')]},
            {name: 'b', state: 1, kind, records: [X.label(0, 0, 'in b')]},
            {name: 'c', state: 2, records: [X.label(0, 0, 'in c')]},
          ],
        }),
        ...others,
      });

    // Two sheets, and the first one needs 88 MB only for its text. So nobody reads it with less memory
    const LITTLE = {memoryMB: isRust ? 25 : 80};
    const makeBigSheet = async () => {
      const workbook = new ExcelJS.Workbook();
      ['big', 'small'].forEach(name => workbook.addWorksheet(name).addRow([1]));
      const rows = `<row>${'<c><v>1</v></c>'.repeat(100)}</row>`.repeat(60000);
      return patch(Buffer.from(await workbook.xlsx.writeBuffer()), {
        [SHEET]: text => text.replace(/<sheetData>.*<\/sheetData>/, () => `<sheetData>${rows}</sheetData>`),
      });
    };

    let big;
    const withBigSheet = () => {
      big = big || makeBigSheet();
      return big;
    };
    after(() => {
      big = undefined;
    });

    it('have a list, in their order, without their cells', async () => {
      expect(await listed(await three())).to.deep.equal(['a visible,b & <c> hidden,d veryHidden', false]);
      expect(await listed(Buffer.from('1,2'), {format: 'csv'})).to.deep.equal(['sheet1 visible', false]);
      expect(await listed(Buffer.from('1,2'), {format: 'csv', csv: {sheetName: 'x'}})).to.deep.equal(['x visible', false]);
      if (isRust) expect(await listed(old())).to.deep.equal(['a visible,b hidden,c veryHidden', false]);
      // millions of cells are not in the way
      expect(await listed(await withBigSheet(), LITTLE)).to.deep.equal(['big visible,small visible', false]);
    });

    it('are the same as those of the rows', async () => {
      const folders = [DATA, path.join(__dirname, '../integration/data')];
      const files = [].concat(...folders.map(dir => fs.readdirSync(dir).map(name => path.join(dir, name))));
      for (const file of files.filter(name => /\.(xlsx|xlsm|xls)$/.test(name))) {
        const seen = [];
        try {
          for await (const {sheet} of readRows(file, {memoryMB: 1000})) if (!seen.some(({id}) => id === sheet.id)) seen.push(sheet);
        } catch (error) {
          continue;
        }
        const {sheets} = await listSheets(file);
        expect(sheets.filter(({type}) => type === 'worksheet'), path.basename(file)).to.deep.equal(seen);
      }
    }).timeout(90000);

    it('say if there are macros', async () => {
      const hasMacros = async (...args) => (await listed(...args))[1];
      expect(await hasMacros(path.join(DATA, 'macros.xlsm'))).to.equal(true);
      expect(await hasMacros(path.join(DATA, 'page.xlsx'))).to.equal(false);
      const TYPES = '[Content_Types].xml';
      const types = override => async () => patch(await three(), {[TYPES]: text => text.replace('</Types>', `${override}</Types>`)});
      const odd = types('<Override PartName="/xl/a.bin" ContentType="application/vnd.ms-office.vba&#80;roject"/>');
      expect(await hasMacros(await odd())).to.equal(true);
      const sheet = types('<Override PartName="/xl/a.xml" ContentType="application/vnd.ms-excel.macrosheet+xml"/>');
      expect(await hasMacros(await sheet())).to.equal(true);
      if (!isRust) return;
      expect(await hasMacros(path.join(DATA, 'macros.xls'))).to.equal(true);
      expect(await hasMacros(path.join(DATA, 'page.xls'))).to.equal(false);
      // a sheet with macros of Excel 4.0
      expect(await listed(old(1))).to.deep.equal(['a visible,b hidden,c veryHidden', true]);
    });

    describe('that have no rows', () => {
      const typesOf = async file => (await listSheets(file)).sheets.map(({name, type}) => `${name} ${type}`).join();
      const withCharts = () => {
        const workbook = new ExcelJS.Workbook();
        const chart = {type: 'line', data: 'a!A1:B3'};
        workbook.addWorksheet('a').addRows([['n', 'v'], ['x', 1], ['y', 2]]);
        workbook.addChartsheet('first chart', chart);
        workbook.addChartsheet('second chart', chart);
        workbook.addWorksheet('b').addRow(['in b']);
        workbook.addChartsheet('last chart', chart);
        return workbook;
      };
      const isRefused = async (file, name, kind) => {
        const {sheets} = await listSheets(file);
        const place = sheets.findIndex(sheet => sheet.name === name) + 1;
        for (const item of [name, place]) {
          const error = await errorOf(file, {sheets: [item]});
          expect(error.code).to.equal('OXCEL_NO_SHEET');
          expect(error.message).to.include(`"${name}" is ${kind}`).and.include("type is 'worksheet'");
        }
      };

      it('are in the list, in the place that Excel shows', async () => {
        const file = Buffer.from(await withCharts().xlsx.writeBuffer());
        const wanted = 'a worksheet,first chart chartsheet,second chart chartsheet,b worksheet,last chart chartsheet';
        expect(await typesOf(file)).to.equal(wanted);
        const {sheets} = await listSheets(file, {maxSheets: 2});
        expect(new Set(sheets.map(({id}) => id)).size).to.equal(5);
        expect((await all(file, {sheets: [4]})).sheets).to.deep.equal({b: {1: [, 'in b']}});
        await isRefused(file, 'second chart', 'a chart sheet');
      });

      it('do not stop a read of all the sheets', async () => {
        const file = Buffer.from(await withCharts().xlsx.writeBuffer());
        for (const options of [{}, {maxSheets: 2}]) expect(Object.keys((await all(file, options)).sheets)).to.deep.equal(['a', 'b']);
        expect(await codeOf(file, {maxSheets: 1})).to.equal('OXCEL_LIMIT');
      });

      it('are in the list whatever the names of their parts', async () => {
        const JSZip = require('jszip');
        const zip = await JSZip.loadAsync(await withCharts().xlsx.writeBuffer());
        const move = async (from, to) => {
          zip.file(to, await zip.file(from).async('nodebuffer'));
          zip.remove(from);
        };
        await move('xl/chartsheets/sheet2.xml', 'xl/other/Panel.xml');
        await move('xl/chartsheets/_rels/sheet2.xml.rels', 'xl/other/_rels/Panel.xml.rels');
        for (const [name, from, to] of [
          ['[Content_Types].xml', '/xl/chartsheets/sheet2.xml', '/xl/other/Panel.xml'],
          ['xl/_rels/workbook.xml.rels', 'chartsheets/sheet2.xml', 'other/Panel.xml'],
        ]) {
          const text = await zip.file(name).async('string');
          expect(text).to.include(from);
          zip.file(name, text.replace(from, to));
        }
        expect(await typesOf(await zip.generateAsync({type: 'nodebuffer'}))).to.include('second chart chartsheet,b worksheet');
      });

      it('are in the list of an .xls too', async function() {
        if (!isRust) this.skip();
        const [macro, chart] = [old(1), old(2)];
        expect(await typesOf(macro)).to.equal('a worksheet,b macrosheet,c worksheet');
        expect(await typesOf(chart)).to.equal('a worksheet,b chartsheet,c worksheet');
        await isRefused(macro, 'b', 'a sheet of Excel 4.0 macros');
        await isRefused(chart, 'b', 'a chart sheet');
        for (const file of [macro, chart]) {
          expect((await all(file, {sheets: [3]})).sheets).to.deep.equal({c: {1: [, 'in c']}});
          expect(Object.keys((await all(file)).sheets)).to.deep.equal(['a', 'c']);
        }
      });
    });

    it('may be only some, by their name or place, and nobody reads the others', async () => {
      const sources = [[await three(), 'b & <c>', 'd']];
      if (isRust) sources.push([old(), 'b', 'c']);
      for (const [file, second, third] of sources) {
        const names = async sheets => Object.keys((await all(file, {sheets, maxSheets: 2})).sheets);
        expect(await names([second])).to.deep.equal([second]);
        expect(await names([2])).to.deep.equal([second]);
        expect(await names([3, 'a'])).to.deep.equal(['a', third]);
        expect(await names([1, 'a'])).to.deep.equal(['a']);
        expect((await all(file, {sheets: [2]})).sheets[second][1][1]).to.equal('in b');
        expect(await codeOf(file, {sheets: [1, 2, 3], maxSheets: 2})).to.equal('OXCEL_LIMIT');
        for (const missing of ['A', 4]) {
          const error = await errorOf(file, {sheets: ['a', missing]});
          expect([error.code, error.message.includes(missing)]).to.deep.equal(['OXCEL_NO_SHEET', true]);
        }
      }
      const csv = Buffer.from('1,2');
      expect((await all(csv, {format: 'csv', sheets: [1]})).sheets.sheet1[1][2]).to.equal(2);
      expect(await codeOf(csv, {format: 'csv', sheets: ['x']})).to.equal('OXCEL_NO_SHEET');
      if (!engine) return;
      // the one that is not wanted has too much
      const file = await withBigSheet();
      const options = {...LITTLE, maxCells: 1};
      expect((await all(file, {...options, sheets: ['small']})).sheets).to.deep.equal({small: {1: [, 1]}});
      expect(await codeOf(file, {...LITTLE, sheets: [1]})).to.equal('OXCEL_MEMORY');
    });

    it('are counted before their cells', async function() {
      if (!engine) this.skip();
      const two = await withBigSheet();
      expect(await codeOf(two, {...LITTLE, maxSheets: 1})).to.equal('OXCEL_LIMIT');
    });

    it('have no list if the file is wrong', async () => {
      const code = async (...args) => {
        try {
          await listSheets(...args);
        } catch (error) {
          return error.code || error.name;
        }
        return undefined;
      };
      expect(await code(Buffer.from('junk'))).to.equal('OXCEL_INVALID_FILE');
      expect(await code(path.join(folder(), 'none.xlsx'))).to.equal('ENOENT');
      expect(await code(X.container({EncryptionInfo: Buffer.alloc(100), EncryptedPackage: Buffer.alloc(5000)}))).to.equal('OXCEL_PASSWORD');
      expect(await code(await three(), {maxSheets: 2})).to.equal('OXCEL_LIMIT');
      expect(await code(await three(), {maxRows: 2})).to.equal('TypeError');
      const start = Date.now();
      process.env.OXCEL_CHILD = CHILD;
      expect(await code(Buffer.from('do:list[[2,"[1,\\"a\\",\\"visible\\",\\"worksheet\\"]"],[3,"[0,1,[1]]"]]'), {timeoutMs: 5000})).to.equal('OXCEL_CRASHED');
      expect(await code(Buffer.from('do:list[[5,"null"]]'), {timeoutMs: 5000})).to.equal('OXCEL_CRASHED');
      expect(Date.now() - start).to.be.below(5000);
    });
  });

  describe('plain values', () => {
    const DAY = new Date(Date.UTC(2026, 0, 15));

    it('are numbers, texts, booleans, dates, errors and null', async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('one');
      sheet.addRow([
        1.5,
        'text',
        false,
        DAY,
        undefined,
        {error: '#N/A'},
        {richText: [{text: 'a'}, {font: {bold: true}, text: 'b'}]},
        {text: 'link', hyperlink: 'https://example.com'},
        {text: {richText: [{text: 'c'}, {text: 'd'}]}, hyperlink: 'https://example.com'},
        {formula: 'A1*2', result: 3},
        {formula: '1/0', result: {error: '#DIV/0!'}},
        {formula: 'D1', result: DAY},
        '#N/A',
      ]);
      sheet.getCell('D1').numFmt = 'dd/mm/yyyy';
      sheet.getCell('L1').numFmt = 'dd/mm/yyyy';
      const {sheets, noResult} = await all(await workbook.xlsx.writeBuffer(), {values: 'plain'});
      const wanted = [null, 1.5, 'text', false, DAY, null, {error: '#N/A'}, 'ab', 'link', 'cd', 3, {error: '#DIV/0!'}, DAY, '#N/A'];
      expect(sheets.one[1]).to.deep.equal(wanted);
      expect(noResult).to.equal(0);
    });

    // LibreOffice, openpyxl and others may leave the result out
    it('a formula without a result is not an empty cell, and an empty text is a result', async () => {
      const file = await withRows(
        '<row r="1"><c r="A1"><f>1+1</f></c><c r="B1"><f>1+1</f><v></v></c><c r="C1"><f>1+1</f><v/></c><c r="D1" t="str"><f>""</f><v></v></c>' +
          '<c r="E1" t="str"><f>""</f><v/></c><c r="F1" t="str"><f t="shared" ref="F1:F2" si="0">""</f><v></v></c><c r="G1"><v>1</v></c></row>'
      );
      const plain = await all(file, {values: 'plain'});
      expect(plain.sheets.one[1]).to.deep.equal([null, null, null, null, '', '', '', 1]);
      expect(plain.noResult).to.equal(3);
      const full = await all(file);
      expect(full.noResult).to.equal(3);
      expect(full.sheets.one[1][1]).to.deep.equal({formula: '1+1'});
      expect(full.sheets.one[1][4]).to.deep.equal({formula: '""', result: ''});
      // and the ordinary read is as it was
      expect((await load(file)).worksheets[0].getCell('D1').value).to.deep.equal({formula: '""'});
    });

    it('a result is there without the text of its formula', async () => {
      const file = await withRows(
        '<row r="1"><c r="A1"><f t="dataTable" ref="A1:A2" dt2D="0" r1="B1"/><v>5</v></c><c r="B1"><f t="dataTable" ref="B1:B2" r1="B1"/></c>' +
          '<c r="C1"><f t="shared" si="9"/><v>7</v></c><c r="D1"><f t="shared" si="9"/></c><c r="E1"><f t="array" ref="E1:E2">SUM(A1)</f><v>3</v></c></row>'
      );
      const {sheets, noResult} = await all(file, {values: 'plain'});
      expect(sheets.one[1]).to.deep.equal([null, 5, null, 7, null, 3]);
      expect(noResult).to.equal(2);
    });

    it('are the same from an .xlsx, an .xls and a .csv', async () => {
      const wanted = {1: [null, 'name', 'total', 'day'], 2: [null, 'Ana', 10.5, DAY], 4: [null, 'José', -3, null]};
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('one');
      sheet.addRow(['name', 'total', 'day']);
      sheet.addRow(['Ana', 10.5, DAY]);
      sheet.addRow([]);
      sheet.addRow(['José', -3]);
      sheet.getCell('C2').numFmt = 'yyyy-mm-dd';
      const sources = [
        [await workbook.xlsx.writeBuffer(), {}],
        [Buffer.from('name,total,day\nAna,10.5,2026-01-15\n,,\nJosé,-3,\n'), {format: 'csv'}],
      ];
      if (isRust) {
        const records = [
          X.label(0, 0, 'name'),
          X.label(0, 1, 'total'),
          X.label(0, 2, 'day'),
          X.label(1, 0, 'Ana'),
          X.number(1, 1, 10.5),
          X.number(1, 2, 46037, 1),
          X.label(3, 0, 'José'),
          X.number(3, 1, -3),
        ];
        const globals = [X.font('Arial'), X.format(164, 'yyyy-mm-dd'), X.xf(), X.xf({format: 164})];
        sources.push([X.container({Workbook: X.stream({globals, sheets: [{name: 'one', records}]})}), {}]);
      }
      // a server in another time zone
      process.env.TZ = 'America/Sao_Paulo';
      for (const [source, options] of sources) {
        const [rows] = Object.values((await all(source, {...options, values: 'plain'})).sheets);
        // one says that a row has two columns, and another that it has three
        const same = Object.entries(rows).map(([number, values]) => [number, [0, 1, 2, 3].map(i => (values[i] === undefined ? null : values[i]))]);
        expect(Object.fromEntries(same)).to.deep.equal(wanted);
      }
    });
  });

  describe('a CSV', () => {
    const read = async (source, csv, others) => {
      const rows = [];
      let same;
      for await (const block of readRows(source, {format: 'csv', csv, ...others})) {
        block.rows.forEach(({number, values}) => rows.push([number, ...values.slice(1)]));
        if (same) expect([block.csv, block.warnings]).to.deep.equal(same);
        same = [block.csv, block.warnings];
      }
      return {rows, csv: same[0], warnings: same[1]};
    };
    const parser = parserOptions => ({parserOptions});
    const swapped = text => Buffer.from(text, 'utf16le').swap16();
    const inFile = bytes => {
      const file = path.join(folder(), 'a.csv');
      fs.writeFileSync(file, bytes);
      return file;
    };

    it('says its encoding with its first bytes', async () => {
      const text = '\ufeffação,1\n😀,2\n';
      const files = [['utf8', Buffer.from(text)], ['utf16le', Buffer.from(text, 'utf16le')], ['utf16be', swapped(text)]];
      for (const [encoding, bytes] of files) {
        for (const source of [bytes, inFile(bytes)]) {
          // they are right also if the caller thinks that it is another one
          for (const own of [undefined, parser({encoding: 'latin1'})]) {
            const wanted = {rows: [[1, 'ação', 1], [2, '😀', 2]], csv: {delimiter: ',', encoding}, warnings: []};
            expect(await read(source, own)).to.deep.equal(wanted);
          }
        }
      }
    });

    it('has a warning if it is not in UTF-8, and is right with its encoding', async () => {
      const text = 'ação;“1” €';
      const bytes = Buffer.from([0x61, 0xe7, 0xe3, 0x6f, 0x3b, 0x93, 0x31, 0x94, 0x20, 0x80]);
      const {warnings: [{feature, count, message}], rows} = await read(bytes);
      expect([feature, count, rows.length]).to.deep.equal(['encoding', 1, 1]);
      expect(message).to.include("csv: {parserOptions: {encoding: 'windows-1252'}}");
      const right = await read(bytes, parser({encoding: 'Windows-1252'}));
      expect([right.rows, right.warnings]).to.deep.equal([[[1, ...text.split(';')]], []]);
      expect((await read(bytes, parser({encoding: 'latin1'}))).rows[0][1]).to.equal('ação');

      for (const [encoding, wide] of [['utf16le', Buffer.from('é,1\n', 'utf16le')], ['utf16be', swapped('é,1\n')]]) {
        expect((await read(wide)).warnings[0].message).to.include("encoding: 'utf16le'");
        expect(await read(wide, parser({encoding}))).to.deep.equal({rows: [[1, 'é', 1]], csv: {delimiter: ',', encoding}, warnings: []});
      }
    });

    it('may have a letter in two pieces', async () => {
      const PIECE = 256 * 1024;
      for (const [encoding, letter] of [['utf8', '😀'], ['utf16le', '😀'], ['utf16be', '😀']]) {
        const toBytes = text => (encoding === 'utf16be' ? swapped(text) : Buffer.from(text, encoding));
        const size = toBytes('x').length;
        for (let left = 1; left < 5; left++) {
          const start = 'x'.repeat(Math.ceil((PIECE - left) / size) - 2);
          const text = `${start},1\n`.replace(/,1\n$/, `${letter}${letter},1\n`);
          const bytes = toBytes(text);
          for (const source of [bytes, inFile(bytes)]) {
            const {rows, warnings} = await read(source, parser({encoding}));
            expect([rows[0][1] === `${start}${letter}${letter}`, rows[0][2], warnings.length]).to.deep.equal([true, 1, 0]);
          }
        }
      }
      // a letter that is cut where a piece ends, and one that is cut at the end of the file
      const wrong = Buffer.concat([Buffer.alloc(PIECE - 1, 'x'), Buffer.from([0xe7, 0x61])]);
      expect((await read(wrong)).warnings.length).to.equal(1);
      expect((await read(Buffer.from([0x61, 0xc3]))).warnings.length).to.equal(1);
    });

    it('has the delimiter of its first line', async () => {
      const files = {
        'a,b;c\n1,2\n': ',',
        'a;b\n1,5;2\n': ';',
        'a\tb\n1;2\t3\n': '\t',
        'a;b;c\td\n': ';',
        '"a,b";c\n1;2\n': ';',
        '"a ""x"",\nb";c\n': ';',
        '5" pipe, long;c\n': ',',
        '\r\n\r\na;b\r\n': ';',
        'a\n1;2\n': ',',
        a: ',',
        '': ',',
      };
      for (const [text, delimiter] of Object.entries(files)) {
        const {csv} = text ? await read(Buffer.from(text)) : {csv: {delimiter}};
        expect([text, csv.delimiter]).to.deep.equal([text, delimiter]);
      }
      expect((await read(Buffer.from('nome;total\nAna;10\n'))).rows).to.deep.equal([[1, 'nome', 'total'], [2, 'Ana', 10]]);
      const some = parser({skipLines: 1, comment: '#', quote: "'"});
      expect((await read(Buffer.from("#a,b\nx,y\n'a,b';c\n"), some)).rows).to.deep.equal([[1, 'a,b', 'c']]);
      // who says it is right
      const own = await read(Buffer.from('a;b\n'), parser({delimiter: ','}));
      expect([own.rows, own.csv.delimiter]).to.deep.equal([[[1, 'a;b']], ',']);
    });

    it('has a warning if its first line may be wrong about the delimiter', async () => {
      const quiet = {
        'a normal file': 'id,text\n1,a\n2,b\n',
        'one semicolon in a text': 'id,text\n1,a; b\n2,c\n',
        'semicolons in many texts': 'id,text\n1,a; b\n2,c; d\n3,e; f\n',
        'semicolons in some texts, without a header': '1,a; b\n2,c\n3,d; e\n',
        'semicolons in quotes': 'title\n"a;b"\n"c;d"\n',
        'one line': '10,5;20\n',
        'one semicolon after a title': 'title\na;b\nend\n',
        'another count in each line': 'title\na;b\na;b;c\n',
        'nothing to doubt': 'a;b\n1,5;2\n1,5;3\n',
      };
      for (const [name, text] of Object.entries(quiet)) expect((await read(Buffer.from(text))).warnings, name).to.deep.equal([]);

      const doubtful = [
        ['10,5;20\n11,5;30\n', ';', [[1, 10, '5;20'], [2, 11, '5;30']]],
        ['Relatório\nNome;Total\na;1\n', ';', [[1, 'Relatório'], [2, 'Nome;Total'], [3, 'a;1']]],
        ['Vendas, 2026\n\nNome;Total\na;1,5\nfim\n', ';'],
        ['10,5\t20\n11,5\t30\n', '\\t'],
      ];
      for (const [text, sign, wanted] of doubtful) {
        const {rows, csv, warnings: [{feature, count, message}, ...others]} = await read(Buffer.from(text));
        expect([feature, count, others, csv.delimiter]).to.deep.equal(['delimiter', 1, [], ',']);
        expect(message).to.include(`csv: {parserOptions: {delimiter: '${sign}'}}`);
        if (wanted) expect(rows).to.deep.equal(wanted);
        for (const delimiter of [',', ';', '\t']) expect((await read(Buffer.from(text), parser({delimiter}))).warnings).to.deep.equal([]);
      }
      expect((await read(Buffer.from('sep=,\n10,5;20\n11,5;30\n'))).warnings).to.deep.equal([]);
      expect((await read(Buffer.from('Vendas\nNome;Total\na;1\n'), parser({skipLines: 1}))).warnings).to.deep.equal([]);
      // a line that is only in part in the piece that it looks at does not count
      const wide = ['id,text,end', ...[1, 2, 3, 4, 5, 6].map(i => `${i},${i < 3 ? 'a; b' : 'a'}${'x'.repeat(250000)},c`)].join('\n');
      expect((await read(Buffer.from(wide))).warnings).to.deep.equal([]);
      // only the first lines count
      expect((await read(Buffer.from(`${'x\n'.repeat(20)}a;b\na;b\n`))).warnings).to.deep.equal([]);
    });

    it('has the dates of Brazil with their formats', async () => {
      const text = Buffer.from('a;05-03-2026;05/03/2026;2026-03-05\n');
      const day = new Date(Date.UTC(2026, 2, 5));
      const {rows} = await read(text, {dateFormats: ['DD/MM/YYYY', 'DD-MM-YYYY', 'YYYY-MM-DD']});
      expect(rows).to.deep.equal([[1, 'a', day, day, day]]);
      expect((await read(text)).rows).to.deep.equal([[1, 'a', new Date(Date.UTC(2026, 4, 3)), '05/03/2026', day]]);
    });

    it('may say its delimiter in a line for Excel, that is no row', async () => {
      for (const text of ['sep=;\r\na,b;c\r\n', '"sep=;"\na,b;c\n', '\ufeffSEP=;\na,b;c\n']) {
        for (const bytes of [Buffer.from(text), Buffer.from(`\ufeff${text.replace('\ufeff', '')}`, 'utf16le')]) {
          const {rows, csv} = await read(bytes);
          expect([rows, csv.delimiter]).to.deep.equal([[[1, 'a,b', 'c']], ';']);
        }
      }
      const bytes = Buffer.from('sep=|\na|b\n1|2\n');
      expect((await read(bytes)).rows).to.deep.equal([[1, 'a', 'b'], [2, 1, 2]]);
      expect((await read(bytes, parser({delimiter: '|'}))).rows.length).to.equal(2);
      expect((await read(bytes, parser({headers: true}))).rows.length).to.equal(2);
      // this caller knows the line
      for (const own of [{skipLines: 1}, {skipRows: 1}]) expect((await read(bytes, parser(own))).rows.length).to.equal(2);
    });

    it('takes all the options of fast-csv', async () => {
      // it is not in the exports of fast-csv
      const {parserOptions: known} = require('fast-csv').parse();
      const {PARSER_OPTIONS} = verquire('isolated/csv');
      const made = ['escapedDelimiter', 'escapeChar', 'supportsComments', 'NEXT_TOKEN_REGEXP', 'limitRows'];
      expect(PARSER_OPTIONS.slice().sort()).to.deep.equal(Object.keys(known).filter(name => !made.includes(name)).sort());
      expect((await read(Buffer.from('a,b\n'), parser({objectMode: false}))).rows).to.deep.equal([[1, 'a', 'b']]);
      const error = await errorOf(Buffer.from('a'), {format: 'csv', csv: {delimiter: ';'}});
      expect(error.message).to.equal('csv has no option delimiter. It is one of csv.parserOptions');
    });

    it('is the same as before for workbook.csv', async () => {
      const {Readable} = require('stream');
      const sheet = await new ExcelJS.Workbook().csv.read(Readable.from([Buffer.from('sep=;\na;b\n')]));
      expect([sheet.getCell('A1').value, sheet.getCell('A2').value]).to.deep.equal(['sep=;', 'a;b']);
    });
  });

  describe('a file that is no Excel file', () => {
    const messageOf = async (source, ask = errorOf) => {
      const {code, message} = await ask(source);
      return `${code} ${message}`;
    };
    const zipOf = files => {
      const zip = verquire('engine/zip');
      return zip.build(files.map(([name, text]) => ({name, method: 0, crc: 0, size: text.length, data: [Buffer.from(text)]})));
    };
    const files = {
      'a text document': [zipOf([['mimetype', 'application/vnd.oasis.opendocument.text'], ['content.xml', '<a/>']]), '.odt'],
      'a web page': [Buffer.from('\ufeff\r\n<!DOCTYPE html>\n<html lang="pt"><table><tr><td>1'), 'web page'],
      'a table of a web page in UTF-16': [Buffer.from('\ufeff<table border="1"><tr><td>1', 'utf16le'), 'web page'],
      'an XML Spreadsheet 2003': [
        Buffer.from('<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"/>'),
        'XML Spreadsheet 2003',
      ],
      'a CSV without its format': [Buffer.from('nome;a\xe7\xe3o\r\n1;2', 'latin1'), "format: 'csv'"],
      'a file without a byte': [Buffer.alloc(0), 'is empty'],
    };
    Object.entries(files).forEach(([name, [bytes, words]]) => {
      it(`says that it is ${name}`, async () => {
        const file = path.join(folder(), 'a.xls');
        fs.writeFileSync(file, bytes);
        const list = source => listSheets(source).catch(error => error);
        for (const message of [await messageOf(bytes), await messageOf(file), await messageOf(file, list)]) {
          expect(message).to.match(/^OXCEL_INVALID_FILE /).and.include(words);
        }
      });
    });

    it('has the error of an ordinary read if nobody knows what it is', async () => {
      for (const bytes of [Buffer.from('%PDF-1.7\n1 0 obj'), Buffer.from([1, 2, 3, 4]), (await fileOf([[1]])).slice(0, 500)]) {
        const {message} = await load(bytes).catch(error => error);
        expect(await messageOf(bytes)).to.equal(`OXCEL_INVALID_FILE ${message}`);
      }
    });
  });

  describe('a damaged file', () => {
    it('has the warnings of an ordinary read, also those of formulas without a text', async () => {
      const wb = new ExcelJS.Workbook();
      wb.addWorksheet('a').getCell('A1').value = {formula: '1+1', result: 2};
      wb.addWorksheet('b').getCell('A1').value = {formula: '1+1', result: 3};
      const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
      for (const name of ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']) {
        zip.file(name, (await zip.file(name).async('string')).replace('<f>1+1</f>', '<f t="shared" si="0"/>'));
      }
      const buffer = await zip.generateAsync({type: 'nodebuffer'});
      const usual = new ExcelJS.Workbook();
      await usual.xlsx.load(buffer);
      expect(usual.warnings.map(({feature, worksheet, count}) => [feature, worksheet, count])).to.deep.equal([['formulas', 'a', 1], ['formulas', 'b', 1]]);
      for await (const block of readRows(buffer)) expect(block.warnings).to.deep.equal(usual.warnings);
      for await (const block of readRows(buffer, {sheets: ['b']})) expect(block.warnings).to.deep.equal(usual.warnings.slice(1));
    });

    const JSZip = require('jszip');
    const THEME = 'xl/theme/theme1.xml';
    const STRINGS = 'xl/sharedStrings.xml';
    // `undefined` takes a part away
    const change = async parts => {
      const workbook = new ExcelJS.Workbook();
      ['one', 'empty', 'two'].forEach(name => workbook.addWorksheet(name));
      workbook.worksheets.filter(({name}) => name !== 'empty').forEach(sheet => sheet.addRow(['text', 5]));
      const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
      Object.entries(parts).forEach(([name, content]) => (content === undefined ? zip.remove(name) : zip.file(name, content)));
      return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
    };
    const warningsOf = async (source, options) => {
      const lists = [];
      for await (const {warnings} of readRows(source, options)) lists.push(warnings);
      lists.forEach(list => expect(list).to.equal(lists[0]));
      return lists[0];
    };

    it('that opens has its rows, and says in each block what is damaged', async () => {
      for (const content of [undefined, '<a:theme']) {
        const file = await change({[THEME]: content});
        const {warnings} = await load(file);
        expect(warnings.some(({feature, message}) => feature === 'parts' && message.startsWith(THEME))).to.equal(true);
        expect(await warningsOf(file)).to.deep.equal(warnings);
        expect((await all(file)).sheets.two[1]).to.deep.equal([, 'text', 5]);
      }
      expect(await warningsOf(await change({}))).to.deep.equal([]);
      expect(await warningsOf(Buffer.from('1,2'), {format: 'csv'})).to.deep.equal([]);
    });

    it('without a sheet that the workbook speaks of says so', async () => {
      const [{worksheet, message}] = await warningsOf(await change({'xl/worksheets/sheet3.xml': undefined}));
      expect([worksheet, message.includes('xl/worksheets/sheet3.xml is missing')]).to.deep.equal(['two', true]);
      const none = Object.fromEntries([1, 2, 3].map(i => [`xl/worksheets/sheet${i}.xml`, undefined]));
      const error = await errorOf(await change(none));
      expect([error.code, /no worksheet.*sheet1\.xml is missing/.test(error.message)]).to.deep.equal(['OXCEL_INVALID_FILE', true]);
    });

    it('that has no data without a part gives the error of an ordinary read, with its name', async () => {
      const damages = [[STRINGS, undefined], [STRINGS, '<sst><si>'], [SHEET, '<worksheet><sheetData><row r="1">'], ['xl/workbook.xml', '']];
      for (const [name, content] of damages) {
        const file = await change({[name]: content});
        const ordinary = await load(file).catch(error => error);
        expect([ordinary.part, ordinary.message.includes(name)]).to.deep.equal([name, true]);
        const {code, message, part} = await errorOf(file);
        expect({code, message, part}).to.deep.equal({code: 'OXCEL_INVALID_FILE', message: ordinary.message, part: name});
      }
    });

    it('has the same sheets in a list as in an ordinary read, or the same error', async () => {
      const BOOK = 'xl/workbook.xml';
      const RELS = 'xl/_rels/workbook.xml.rels';
      const names = ({sheets}) => sheets.map(({name}) => name);
      for (const parts of [{[THEME]: '<a'}, {[STRINGS]: undefined}, {'[Content_Types].xml': undefined}]) {
        expect(names(await listSheets(await change(parts)))).to.deep.equal(['one', 'empty', 'two']);
      }
      expect(names(await listSheets(await change({'xl/worksheets/sheet3.xml': undefined})))).to.deep.equal(['one', 'empty']);
      for (const [name, content] of [[BOOK, ''], [BOOK, '<workbook><sheets>'], [RELS, '<Relationships><a']]) {
        const file = await change({[name]: content});
        const {code, message, part} = await errorOf(file);
        const error = await listSheets(file).catch(other => other);
        expect(code).to.equal('OXCEL_INVALID_FILE');
        expect(message).to.include(name);
        expect([error.code, error.message, error.part]).to.deep.equal([code, message, part]);
      }
      // only one answer is possible
      expect(names(await listSheets(await patch(await fileOf([[1]]), {[RELS]: () => ''})))).to.deep.equal(['one']);
    });

    it('is read without the sheet that is damaged', async () => {
      const file = await change({[SHEET]: '<worksheet><sheetData><row r="1">'});
      expect(await codeOf(file)).to.equal('OXCEL_INVALID_FILE');
      expect((await all(file, {sheets: ['two']})).sheets).to.deep.equal({two: {1: [, 'text', 5]}});
      expect(await codeOf(file, {sheets: [1]})).to.equal('OXCEL_INVALID_FILE');
      // there is no room for another content
      const empty = await change({[SHEET]: ''});
      expect((await all(empty, {sheets: ['two']})).sheets).to.deep.equal({two: {1: [, 'text', 5]}});
      const other = await change({[THEME]: '<a:theme'});
      expect((await warningsOf(other, {sheets: [3]})).length).to.equal(1);
    });

    describe('with allowIncomplete', () => {
      const LEFT = {allowIncomplete: true};
      const incomplete = list => list.filter(({feature}) => feature === 'incomplete');
      // its texts and what comes after them are not there, or some of its last sheet is not either
      const cut = async (rows, before) => {
        const workbook = new ExcelJS.Workbook();
        ['one', 'two', 'three'].forEach(name => {
          const sheet = workbook.addWorksheet(name);
          for (let i = 1; i <= rows; i++) sheet.addRow([i, `text ${i}`]);
        });
        const {list, unpack, build} = require('../../lib/engine/zip');
        const FIRST = ['[Content_Types].xml', '_rels/.rels', 'xl/_rels/workbook.xml.rels', 'xl/workbook.xml'];
        const isFirst = ({name}) => FIRST.includes(name);
        const entries = list(Buffer.from(await workbook.xlsx.writeBuffer()));
        const inOrder = [...entries.filter(isFirst), ...entries.filter(entry => !isFirst(entry))];
        const bytes = build(await Promise.all(inOrder.map(async entry => ({...entry, method: 0, data: [await unpack(entry)]}))));
        return bytes.subarray(0, bytes.indexOf(before));
      };

      it('has the rows and the warnings of an ordinary read', async () => {
        const file = await cut(2500, '<si>');
        expect(await codeOf(file)).to.equal('OXCEL_INVALID_FILE');
        expect(await codeOf(file, {allowIncomplete: false})).to.equal('OXCEL_INVALID_FILE');
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.load(file, LEFT);
        const warnings = await warningsOf(file, LEFT);
        expect(warnings).to.deep.equal(workbook.warnings);
        const [first, ...others] = incomplete(warnings);
        expect(others.map(({worksheet, part}) => worksheet || part)).to.deep.equal(['two', 'three', STRINGS]);
        expect(first).to.include({worksheet: 'one', part: SHEET, count: 2500, lastCell: 'B2500'});
        expect(first.cells).to.have.lengthOf(1000);
        expect((await all(file, {...LEFT, values: 'plain'})).sheets.two[2500]).to.deep.equal([null, 2500]);
        const folderOf = folder();
        const name = path.join(folderOf, 'cut.xlsx');
        fs.writeFileSync(name, file);
        expect(await warningsOf(name, LEFT)).to.deep.equal(workbook.warnings);
      });

      it('has a list of the sheets, and warnings only about those that are read', async () => {
        const file = await cut(20, '<sst');
        const {sheets} = await listSheets(file, LEFT);
        expect(sheets.map(({name}) => name)).to.deep.equal(['one', 'two', 'three']);
        const error = await listSheets(file).catch(other => other);
        expect(error.code).to.equal('OXCEL_INVALID_FILE');
        const options = {...LEFT, sheets: ['two']};
        expect(Object.keys((await all(file, options)).sheets)).to.deep.equal(['two']);
        const sheetsOf = incomplete(await warningsOf(file, options)).filter(({worksheet}) => worksheet);
        expect(sheetsOf.map(({worksheet, count}) => [worksheet, count])).to.deep.equal([['two', 20]]);
        expect(await codeOf(file, {...LEFT, maxSheets: 2})).to.equal('OXCEL_LIMIT');
        expect(await codeOf(file, {...LEFT, maxRows: 19})).to.equal('OXCEL_LIMIT');
        expect((await all(file, {...options, maxRows: 20, maxSheets: 1})).sheets.two[20]).to.deep.equal([, 20]);
      });

      it('takes a file with many sheets that lack a lot', async () => {
        const workbook = new ExcelJS.Workbook();
        for (let i = 0; i < 150; i++) {
          const sheet = workbook.addWorksheet(`sheet ${i}`);
          for (let row = 0; row < 1100; row++) sheet.addRow([1, 'a']);
        }
        const file = await patch(await workbook.xlsx.writeBuffer(), {[STRINGS]: '<sst>'});
        const list = incomplete(await warningsOf(file, {...LEFT, memoryMB: 512})).filter(({worksheet}) => worksheet);
        expect(list).to.have.lengthOf(150);
        list.forEach(({count, cells = []}, i) => expect([count, cells.length]).to.deep.equal([1100, i < 100 ? 1000 : 0]));
      });

      it('does the same with an old .xls', async () => {
        if (!isRust) return;
        const globals = [X.font('Arial'), X.xf()];
        const sheets = ['a', 'b'].map(name => ({name, records: [X.number(0, 0, 1), X.shared(1, 0, 5)]}));
        const file = X.container({Workbook: X.stream({globals, sheets})});
        expect(await codeOf(file)).to.equal('OXCEL_INVALID_FILE');
        const [warning, ...others] = incomplete(await warningsOf(file, {...LEFT, sheets: [2]}));
        expect(others).to.deep.equal([]);
        expect(warning).to.deep.include({worksheet: 'b', count: 1, cells: ['A2'], part: 'Workbook/b'});
        expect((await listSheets(file, LEFT)).sheets).to.have.lengthOf(2);
      });

      it('needs true or false', async () => {
        const file = await fileOf([[1]]);
        expect((await errorOf(file, {allowIncomplete: 1})).name).to.equal('TypeError');
        expect((await all(file, LEFT)).sheets).to.deep.equal({one: {1: [, 1]}});
      });
    });

    it('has the same limits', async () => {
      const file = await change({[THEME]: '<a:theme'});
      expect(await codeOf(file, {maxCols: 1})).to.equal('OXCEL_LIMIT');
      expect(await codeOf(file, {maxSheets: 2})).to.equal('OXCEL_LIMIT');
      // the original code only has the limit for the memory
      if (!engine) return;
      process.env.OXCEL_MAX_UNPACKED_MB = '1';
      const big = await change({[THEME]: `<a:theme>${' '.repeat(3 * MB)}`});
      expect(await codeOf(big)).to.equal('OXCEL_MEMORY');
    });
  });

  describe('a file with more than the limits', () => {
    it('is an error, and never a file that is cut', async () => {
      const workbook = new ExcelJS.Workbook();
      workbook.addWorksheet('a').addRows([[1, 2, 3], [], [4, 5, 6]]);
      workbook.addWorksheet('b').addRows([[1]]);
      // only a style: it has no value, so it does not count
      workbook.getWorksheet('b').getCell('Z99').font = {bold: true};
      const bytes = await workbook.xlsx.writeBuffer();
      const enough = {maxSheets: 2, maxRows: 2, maxCols: 3, maxCells: 7};
      await all(bytes, enough);
      for (const name of Object.keys(enough)) {
        const error = await errorOf(bytes, {...enough, [name]: enough[name] - 1});
        expect(error.code, name).to.equal('OXCEL_LIMIT');
        expect(error.message).to.include(enough[name] - 1);
      }
      const csv = Buffer.from('1,2,3\n4,5,6\n');
      await all(csv, {format: 'csv', maxRows: 2, maxCols: 3, maxCells: 6});
      for (const limit of [{maxRows: 1}, {maxCols: 2}, {maxCells: 5}]) {
        expect(await codeOf(csv, {format: 'csv', ...limit})).to.equal('OXCEL_LIMIT');
      }
    });

    it('is refused before it takes the memory', async function() {
      if (!engine) this.skip();
      // 1.2 million cells
      const row = `<row>${'<c><v>1</v></c>'.repeat(100)}</row>`;
      const file = await withRows(row.repeat(12000));
      const memoryMB = isRust ? 40 : 100;
      expect(await codeOf(file, {memoryMB, maxCells: 5000})).to.equal('OXCEL_LIMIT');
      expect(await codeOf(file, {memoryMB, maxRows: 100})).to.equal('OXCEL_LIMIT');
      expect(await codeOf(file, {memoryMB, maxCols: 50})).to.equal('OXCEL_LIMIT');
    });

    it('counts the cells of all the sheets', async () => {
      const workbook = new ExcelJS.Workbook();
      for (let i = 0; i < 10; i++) workbook.addWorksheet(`s${i}`).addRows(Array(10).fill([1, 2]));
      const file = await workbook.xlsx.writeBuffer();
      await all(file, {maxCells: 200});
      expect(await codeOf(file, {maxCells: 199})).to.equal('OXCEL_LIMIT');
    });

    it('a long text full of what JSON uses is only a text', async () => {
      const text = '{[,"\\\u0001\ud83d'.repeat(300000);
      const {sheets} = await all(Buffer.from(`"${text.replace(/"/g, '""')}"\n`), {format: 'csv', memoryMB: 500});
      // half an emoji does not get through a Buffer
      expect(sheets.sheet1[1][1] === Buffer.from(text).toString()).to.equal(true);
    });

    it('one cell at the end of the sheet costs nothing, and the dimension of the sheet means nothing', async () => {
      const file = await patch(await withRows('<row r="1"><c r="A1"><v>1</v></c></row><row r="1048576"><c r="XFD1048576"><v>2</v></c></row>'), {
        [SHEET]: text => text.replace(/<dimension [^>]*>/, '<dimension ref="A1:XFD1048576"/>'),
      });
      const {sheets} = await all(file, {...SMALL, maxRows: 2, maxCells: 2});
      expect(Object.keys(sheets.one)).to.deep.equal(['1', '1048576']);
      expect(sheets.one[1048576][16384]).to.equal(2);
      expect(await codeOf(file, {maxCols: 100})).to.equal('OXCEL_LIMIT');
    });
  });

  describe('a file that attacks', () => {
    // the memory of this process does not grow, whatever the child does
    let start;
    before(() => {
      if (global.gc) global.gc();
    });
    beforeEach(() => {
      start = process.memoryUsage.rss();
    });
    afterEach(() => {
      expect((process.memoryUsage.rss() - start) / MB).to.be.below(150);
    });

    it('a zip bomb', async () => {
      const bomb = await withBomb(100 * MB);
      expect(bomb.length).to.be.below(MB);
      start = process.memoryUsage.rss();
      expect(await codeOf(bomb, SMALL)).to.equal('OXCEL_MEMORY');
    });

    it('is refused with the name of the option that has the limit', async function() {
      if (!engine) this.skip();
      const bomb = await withBomb(300 * MB);
      const message = async options => (await errorOf(bomb, options)).message;
      process.env.OXCEL_MAX_UNPACKED_MB = '200';
      expect(await message({memoryMB: 100})).to.match(/the limit is 100 MB\. memoryMB changes the limit$/);
      expect(await message({memoryMB: 250})).to.match(/the limit is 200 MB\. OXCEL_MAX_UNPACKED_MB changes the limit$/);
      start = process.memoryUsage.rss();
    });

    it('a zip bomb that says that it is small', async () => {
      const sheet = await withBomb(100 * MB, 1000, SHEET);
      const other = await withBomb(100 * MB, 1000);
      start = process.memoryUsage.rss();
      expect(await codeOf(sheet, SMALL)).to.be.oneOf(['OXCEL_MEMORY', 'OXCEL_INVALID_FILE']);
      // the workbook does not need this one, and the engines find out before they unpack all of it
      let said;
      try {
        for await (const {warnings} of readRows(other, SMALL)) [{message: said}] = warnings;
      } catch (error) {
        said = error.code;
      }
      expect(said).to.match(/^OXCEL_MEMORY$|^xl\/worksheets\/sheet2\.xml cannot be read/);
    });

    it('a sheet with millions of cells', async () => {
      const file = await withRows(`<row>${'<c><v>1</v></c>'.repeat(1000)}</row>`.repeat(4000));
      start = process.memoryUsage.rss();
      expect(await codeOf(file, SMALL)).to.equal('OXCEL_MEMORY');
    });

    it('a small file whose rows are long', async () => {
      const cells = '<c t="s"><v>0</v></c>'.repeat(2000);
      const workbook = new ExcelJS.Workbook();
      workbook.addWorksheet('one').addRow(['x'.repeat(30000)]);
      const file = await patch(await workbook.xlsx.writeBuffer(), {
        [SHEET]: text => text.replace(/<sheetData>.*<\/sheetData>/, `<sheetData>${`<row>${cells}</row>`.repeat(50)}</sheetData>`),
      });
      const error = await errorOf(file, {memoryMB: 256});
      expect(error.code).to.equal('OXCEL_MEMORY');
      expect(error.message).to.match(/^Row 1 has/);
      const short = await patch(file, {[SHEET]: text => text.replace(/<c t="s"><v>0<\/v><\/c>/g, (cell, at) => (at % 100 ? '' : cell))});
      const many = await errorOf(short, {memoryMB: 256, maxResultMB: 5});
      expect([many.code, /maxResultMB/.test(many.message)]).to.deep.equal(['OXCEL_MEMORY', true]);
    });

    it('an .xls with a list that is huge', async function() {
      if (!isRust) this.skip();
      const rows = [];
      // each record has 256 cells in 1 KB
      for (let i = 0; i < 20000; i++) rows.push(X.record(0xbe, X.u16(i, 0), Buffer.alloc(512), X.u16(255)));
      const file = X.container({Workbook: X.stream({sheets: [{name: 'a', records: rows}]})});
      start = process.memoryUsage.rss();
      expect(await codeOf(file, SMALL)).to.equal('OXCEL_MEMORY');
      const strings = X.record(0xfc, X.u32(0xffffffff, 0xffffffff), X.text16('a'));
      const lie = X.container({Workbook: X.stream({globals: [strings], sheets: [{name: 'a', records: [X.number(0, 0, 1)]}]})});
      await all(lie, SMALL).catch(error => expect(error.code).to.equal('OXCEL_INVALID_FILE'));
    });

    it('a file that never ends', async function() {
      if (process.platform === 'win32') this.skip();
      expect(await codeOf('/dev/zero', SMALL)).to.equal('OXCEL_MEMORY');
    });
  });

  describe('an error says what happened', () => {
    it('for files that nobody can read', async () => {
      // a text has a message of its own
      const bytes = Buffer.from([1, 2, 3, 4, 5, 6, 7, 8]);
      const junk = await errorOf(bytes);
      expect(junk).to.be.an.instanceof(ExcelJS.IsolatedReadError);
      expect(junk).to.be.an.instanceof(Error);
      const ordinary = await load(bytes).catch(error => error);
      expect([junk.code, junk.message]).to.deep.equal(['OXCEL_INVALID_FILE', ordinary.message]);
      expect(await codeOf(Buffer.alloc(0))).to.equal('OXCEL_INVALID_FILE');
      const JSZip = require('jszip');
      const document = await new JSZip().file('word/document.xml', '<document/>').generateAsync({type: 'nodebuffer'});
      expect(await codeOf(document)).to.equal('OXCEL_INVALID_FILE');
      expect(await codeOf(path.join(folder(), 'none.xlsx'))).to.equal('ENOENT');
      expect(await codeOf(path.join(folder(), 'none.csv'))).to.equal('ENOENT');
      expect(await codeOf(folder())).to.be.oneOf(['EISDIR', 'EPERM']);
    });

    it('for a file with a password', async () => {
      const locked = X.container({EncryptionInfo: Buffer.alloc(100), EncryptedPackage: Buffer.alloc(5000)});
      expect(await codeOf(locked)).to.equal('OXCEL_PASSWORD');
      if (!isRust) return;
      const old = X.container({Workbook: X.stream({globals: [X.record(0x2f, Buffer.alloc(54))], sheets: [{name: 'a', records: []}]})});
      expect(await codeOf(old)).to.equal('OXCEL_PASSWORD');
    });

    const act = (name, options) => codeOf(Buffer.from(`do:${name}`), {...SMALL, ...options});
    beforeEach(() => {
      process.env.OXCEL_CHILD = CHILD;
    });

    it('for a loop without an end', async () => {
      const start = Date.now();
      expect(await act('loop', {timeoutMs: 400})).to.equal('OXCEL_TIMEOUT');
      expect(Date.now() - start).to.be.within(390, 2500);
    });

    it('for a process that breaks', async () => {
      expect(await act('abort')).to.equal('OXCEL_CRASHED');
      expect(await act('exit')).to.equal('OXCEL_CRASHED');
      expect(await act('noise')).to.equal('OXCEL_CRASHED');
      expect(await act('half')).to.equal('OXCEL_CRASHED');
      expect(await act('frame', {timeoutMs: 5000})).to.equal('OXCEL_CRASHED');
    });

    describe('for a process that a file has taken over', () => {
      const [SHEET_FRAME, ROWS, ERROR, END] = [2, 3, 4, 5];
      const one = [SHEET_FRAME, '[1,"one","visible","worksheet"]'];
      const row = cells => [ROWS, `[0,1,${JSON.stringify(cells)}]`];
      const send = (frames, options) => act(`send${JSON.stringify(frames)}`, {timeoutMs: 20000, ...options});

      it('that sends what is right', async () => {
        process.env.OXCEL_CHILD = CHILD;
        const cells = [[1], 1.5, null, ['n', 'NaN'], ['n', '-0'], ['d', 0], ['u'], {richText: ['a', {text: 'x'}]}];
        const source = Buffer.from(`do:send${JSON.stringify([one, row(cells), [END, 'null']])}`);
        const {sheets} = await all(source);
        expect(sheets.one[1]).to.deep.equal([, 1.5, null, NaN, -0, new Date(0), undefined, {richText: [{text: 'x'}]}]);
        expect(await send([one, [ERROR, '{"message":"no"}']])).to.equal('OXCEL_INVALID_FILE');
        // only the system has such a code
        expect(await send([[ERROR, '{"message":"no","code":"x","isPath":true}']])).to.equal('OXCEL_INVALID_FILE');
      });

      const wrong = {
        'no JSON': [one, [ROWS, 'abc']],
        'a kind that is not there': [[9, 'null']],
        'rows without a sheet': [row([1])],
        'an end that has something': [one, [END, '{}']],
        'a sheet that is no list': [[SHEET_FRAME, '{"name":"one"}']],
        'a sheet without a name': [[SHEET_FRAME, '[1,5,"visible","worksheet"]']],
        'a sheet with more': [[SHEET_FRAME, '[1,"one","visible","worksheet",1]']],
        'a sheet of a type that has no rows': [[SHEET_FRAME, '[1,"one","visible","chartsheet"]']],
        'the delimiter of a file that is no CSV': [[7, '[";","utf8"]'], one],
        'an error without a text': [[ERROR, '{"message":{}}']],
        'an error that is null': [[ERROR, 'null']],
        'rows that are no list': [one, [ROWS, '{"length":3}']],
        'no rows': [one, [ROWS, '[0]']],
        'half a row': [one, [ROWS, '[0,1]']],
        'cells that are no list': [one, [ROWS, '[0,1,{"length":4294967295}]']],
        'a number that is no number': [one, [ROWS, '[0,"1",[1]]']],
        'a row that comes twice': [one, [ROWS, '[0,2,[1],2,[1]]']],
        'a row that goes back': [one, [ROWS, '[0,2,[1]]'], [ROWS, '[0,1,[1]]']],
        'a wrong count of formulas': [one, [ROWS, '[5,1,[1]]']],
        'a list that says it is huge': [one, row([[4294967295], 1])],
        'many holes, again and again': [one, row([[16384], 1, [16384]])],
        'a hole that goes back': [one, row([1, [-1]])],
        'too many columns': [one, [ROWS, '1,', 20000, '[0,1,[', '1]]']],
        'too many rows': [one, [ROWS, `[0,${Array.from({length: 1001}, (item, i) => `${i + 1},[1]`)}]`]],
        'rows that are nearly all holes': [one, [ROWS, `[0,${Array.from({length: 1000}, (item, i) => `${i + 1},[[16384]]`)}]`]],
        'warnings that are no list': [[6, '{}'], one],
        'a warning without a text': [[6, '[{"feature":"parts","count":1}]'], one],
        'a warning with more': [[6, '[{"feature":"parts","count":1,"message":"a","more":{}}]'], one],
        'a warning that is null': [[6, '[null]'], one],
        'a warning with a cell that is none': [[6, '[{"feature":"a","count":1,"message":"a","cells":["A0"]}]'], one],
        'a warning with cells that are no list': [[6, '[{"feature":"a","count":1,"message":"a","cells":"A1"}]'], one],
        'a warning with too many cells': [[6, `[{"feature":"a","count":1,"message":"a","cells":[${Array(1001).fill('"A1"')}]}]`], one],
        'a warning whose last cell is no text': [[6, '[{"feature":"a","count":1,"message":"a","lastCell":1}]'], one],
        'a warning whose part is no text': [[6, '[{"feature":"a","count":1,"message":"a","part":[]}]'], one],
        'warnings after a sheet': [one, [6, '[]']],
        'warnings twice': [[6, '[]'], [6, '[]']],
        'an error with a part that is no text': [[ERROR, '{"message":"a","part":{}}']],
        'an unknown value': [one, row([['x', 1]])],
        'a date that is a text': [one, row([['d', '2026']])],
        'an object that wants to be another': [one, [ROWS, '[0,1,[{"__proto__":{"a":1}}]]']],
        'objects in objects': [one, [ROWS, '{"a":', 5000, '[0,1,[', `1${'}'.repeat(5000)}]]`]],
      };
      Object.entries(wrong).forEach(([name, frames]) => {
        it(`that sends ${name}`, async () => {
          expect(await send(frames)).to.equal('OXCEL_CRASHED');
        });
      });

      it('that sends more than the limits', async () => {
        const two = [one, row([1, 2]), [SHEET_FRAME, '[2,"two","visible","worksheet"]'], row([1, 2])];
        for (const limit of [{maxSheets: 1}, {maxCells: 3}, {maxCols: 0.5}, {maxResultMB: 0.00005}]) {
          expect(await send(two, limit), JSON.stringify(limit)).to.equal('OXCEL_CRASHED');
        }
      });

      it('that sends objects in a plain read', async () => {
        for (const cells of [[{a: 1}], [{error: {}}], [{error: '#N/A', a: 1}], [['a', 1]], [['u']], [[1], 1]]) {
          expect(await send([one, row(cells)], {values: 'plain'}), JSON.stringify(cells)).to.equal('OXCEL_CRASHED');
        }
      });

      it('that sends little that becomes a lot', async () => {
        const before = process.memoryUsage().rss;
        // 90 MB of empty objects would need 2 GB. As bytes they are here twice
        expect(await send([one, [ROWS, '{},', 30e6, '[0,1,[', '{}]]']], {memoryMB: 400})).to.equal('OXCEL_CRASHED');
        expect(await send([[SHEET_FRAME, '{},', 30e6, '[', '{}]']], {memoryMB: 400})).to.equal('OXCEL_CRASHED');
        expect(process.memoryUsage().rss - before).to.be.below(800 * MB);
      });
    });

    it('for a process that wants all the memory', async () => {
      expect(await act('memory')).to.equal('OXCEL_MEMORY');
      expect(await act('objects')).to.equal('OXCEL_MEMORY');
    });

    it('when the file of the child is not there', async () => {
      process.env.OXCEL_CHILD = path.join(folder(), 'none.js');
      const error = await errorOf(Buffer.from('a'));
      expect([error.code, /OXCEL_CHILD/.test(error.message)]).to.deep.equal(['OXCEL_NOT_STARTED', true]);
    });

    it('when there is no Node or Bun to start', async () => {
      const real = Object.getOwnPropertyDescriptor(process, 'execPath');
      Object.defineProperty(process, 'execPath', {value: path.join(folder(), 'none'), configurable: true, writable: true});
      try {
        expect(await act('loop')).to.equal('OXCEL_NOT_STARTED');
      } finally {
        Object.defineProperty(process, 'execPath', real);
      }
    });

    it('and the next read works', async () => {
      for (let i = 0; i < 3; i++) await act('exit', {maxProcesses: 1});
      expect((await all(await fileOf([[1]]), {maxProcesses: 1})).sheets.one[1][1]).to.equal(1);
    });
  });

  // native/src/rows. It reads the rows of most files, and the child in JavaScript those that it refuses
  describe('the small program', () => {
    const reader = verquire('isolated/native').findReader();
    const DATA = path.join(__dirname, 'data');

    // each block, without the size of the blocks
    const read = async (source, options) => {
      const seen = [];
      for await (const {rows, ...block} of readRows(source, {values: 'plain', ...SMALL, ...options})) {
        const last = seen[seen.length - 1];
        if (last && last.sheet.id === block.sheet.id) {
          last.rows.push(...rows);
          last.formulasWithoutResult += block.formulasWithoutResult;
        } else seen.push({...block, rows: [...rows]});
      }
      return seen;
    };
    const inJs = (source, options) => {
      process.env.OXCEL_READER = 'js';
      const result = read(source, options);
      delete process.env.OXCEL_READER;
      return result;
    };
    // without the file of the child, only the program can read it
    const alone = async (source, options) => {
      const {OXCEL_CHILD: child} = process.env;
      process.env.OXCEL_CHILD = path.join(__dirname, 'no-child.js');
      try {
        return await read(source, options);
      } finally {
        if (child === undefined) delete process.env.OXCEL_CHILD;
        else process.env.OXCEL_CHILD = child;
      }
    };
    const rowsOf = ([{rows}]) => rows.map(({number, values}) => [number, ...values.slice(1)]);

    const merged = async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('merged');
      sheet.getCell('A1').value = 'a';
      sheet.getCell('C1').value = 3;
      sheet.getCell('A4').value = new Date(Date.UTC(2026, 0, 2));
      sheet.mergeCells('A1:B2');
      sheet.mergeCells('A4:C4');
      return Buffer.from(await workbook.xlsx.writeBuffer());
    };

    it('may leave out what the cells of a merged area repeat, with each engine', async () => {
      const file = await merged();
      const day = new Date(Date.UTC(2026, 0, 2));
      for (const way of [read, inJs, ...(reader ? [alone] : [])]) {
        const options = {warnings: 'cells'};
        expect(rowsOf(await way(file, options))).to.deep.equal([[1, 'a', 'a', 3], [2, 'a', 'a'], [4, day, day, day]]);
        expect(rowsOf(await way(file, {...options, repeatMerged: false}))).to.deep.equal([[1, 'a', null, 3], [4, day]]);
      }
      const {sheets} = await all(file, {repeatMerged: false});
      expect(sheets.merged[1]).to.have.length(4);
      expect(2 in sheets.merged[1]).to.equal(false);
      expect(sheets.merged).not.to.have.property('2');
    });

    it('may leave out the warnings that are not about cells, with each engine', async () => {
      const file = await patch(await fileOf([[1]]), {'xl/theme/theme1.xml': () => '<a:theme', 'docProps/core.xml': () => ''});
      for (const way of [read, inJs, ...(reader ? [alone] : [])]) {
        const [{warnings, rows}] = await way(file, {warnings: 'cells'});
        expect(warnings).to.deep.equal([]);
        expect(rows).to.have.length(1);
      }
      expect((await read(file))[0].warnings).to.have.length(2);
      // these are about cells
      const lost = await patch(await fileOf([['a']]), {'xl/sharedStrings.xml': text => text.replace('</sst>', '')});
      const isError = codeOf(lost, {values: 'plain', warnings: 'cells'}).then(code => code === 'OXCEL_INVALID_FILE', () => false);
      const isWarning = read(lost, {warnings: 'cells'}).then(([{warnings}]) => warnings.length > 0, () => false);
      expect((await isError) || (await isWarning)).to.equal(true);
    });

    it('takes no other value for its options', async () => {
      const file = await fileOf([[1]]);
      for (const options of [{repeatMerged: 1}, {repeatMerged: 'no'}, {warnings: 'all'}, {warnings: true}]) {
        expect(await codeOf(file, options)).to.match(/^TypeError: /);
      }
    });

    it('is not there for an engine without Rust', () => {
      if (!isRust) expect(reader).to.equal(undefined);
      process.env.OXCEL_ENGINE = 'js';
      expect(verquire('isolated/native').findReader()).to.equal(undefined);
    });

    describe('alone', () => {
      before(function() {
        if (!reader) this.skip();
      });

      it('has the values, the sheets and the warnings of the other one', async () => {
        const names = fs.readdirSync(DATA).filter(name => /\.xlsx?$/.test(name)).map(name => path.join(DATA, name));
        const old = fs.readdirSync(path.join(DATA, 'xls')).filter(name => /\.xls$/.test(name)).map(name => path.join(DATA, 'xls', name));
        const {refusalOf} = require('../../scripts/fuzz-rows');
        let count = 0;
        for (const file of [...names, ...old]) {
          const options = {warnings: 'cells', repeatMerged: count % 2 === 0};
          if ((await refusalOf(fs.readFileSync(file), options)) === undefined) {
            expect(await alone(file, options), file).to.deep.equal(await inJs(file, options));
            count++;
          }
        }
        expect(count).to.be.above(old.length);
      }).timeout(60000);

      it('reads each kind of cell', async () => {
        const styles = '<numFmts count="1"><numFmt numFmtId="170" formatCode="dd/mm/yyyy"/></numFmts>';
        const xfs = '<cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="170" applyNumberFormat="1"/><xf numFmtId="46" applyNumberFormat="1"/></cellXfs>';
        const file = await patch(
          await withRows(
            [
              '<row r="1"><c r="A1"><v>1.5</v></c><c r="C1" t="b"><v>1</v></c><c r="D1" t="e"><v>#N/A</v></c></row>',
              '<row r="3"><c r="A3" t="str"><f>"a"</f><v>a &amp; b</v></c><c r="B3"><f>1+1</f></c><c r="C3" t="inlineStr"><is><t xml:space="preserve"> x_x0041_ </t></is></c></row>',
              '<row r="4"><c r="A4" s="1"><v>46024</v></c><c r="B4" s="1"><v>1</v></c><c r="C4" s="2"><v>1.5</v></c><c r="D4" t="d"><v>2026-01-02T03:04:05Z</v></c></row>',
              '<row r="9"><c r="B9" t="inlineStr"><is><r><t>ri</t></r><r><rPr><b/></rPr><t>ch</t></r></is></c><c r="C9" s="1"/></row>',
            ].join('')
          ),
          {'xl/styles.xml': text => text.replace(/<numFmts.*?(?:<\/numFmts>|\/>)/, '').replace(/(<styleSheet[^>]*>)/, `$1${styles}`).replace(/<cellXfs.*<\/cellXfs>/, xfs)}
        );
        const [block] = await alone(file, {warnings: 'cells'});
        expect(block.formulasWithoutResult).to.equal(1);
        expect(block.sheet).to.deep.equal({id: 1, name: 'one', state: 'visible', type: 'worksheet'});
        expect(rowsOf([block])).to.deep.equal([
          [1, 1.5, null, true, {error: '#N/A'}],
          [3, 'a & b', null, ' xA '],
          [4, new Date(Date.UTC(2026, 0, 2)), new Date(Date.UTC(1900, 0, 1)), new Date(Date.UTC(1899, 11, 31, 12)), new Date(Date.UTC(2026, 0, 2, 3, 4, 5))],
          [9, null, 'rich'],
        ]);
        expect([block]).to.deep.equal(await inJs(file, {warnings: 'cells'}));
      });

      it('reads many rows, from a path and from bytes, and only some sheets', async () => {
        const workbook = new ExcelJS.Workbook();
        const names = ['first', 'second', 'third'];
        names.forEach(name => {
          const sheet = workbook.addWorksheet(name);
          for (let i = 1; i <= 20000; i++) sheet.addRow([i, `${name} ${i}`, i / 7, i % 2 === 0]);
        });
        const file = path.join(folder(), 'many.xlsx');
        await workbook.xlsx.writeFile(file);
        const whole = await alone(file);
        expect(whole.map(({sheet}) => sheet.name)).to.deep.equal(names);
        whole.forEach(({rows, sheet: {name}}) => {
          expect(rows).to.have.length(20000);
          expect(rows[19999]).to.deep.equal({number: 20000, values: [null, 20000, `${name} 20000`, 20000 / 7, true]});
        });
        const some = await alone(fs.readFileSync(file), {sheets: [3, 'first']});
        expect(some).to.deep.equal([whole[0], whole[2]]);
      });

      it('has the errors of the other one for the limits', async () => {
        const file = await fileOf(Array.from({length: 50}, () => [1, 2, 3, 'a long text for the size of the result']));
        const cases = [{maxRows: 49}, {maxCols: 3}, {maxCells: 199}, {maxResultMB: 0.001}];
        for (const options of cases) {
          const own = {values: 'plain', warnings: 'cells', ...SMALL, ...options};
          process.env.OXCEL_READER = 'js';
          const {code, message} = await errorOf(file, own);
          delete process.env.OXCEL_READER;
          process.env.OXCEL_CHILD = 'none.js';
          const error = await errorOf(file, own);
          delete process.env.OXCEL_CHILD;
          expect([error.code, error.message]).to.deep.equal([code, message]);
        }
        expect(await alone(file, {maxRows: 50, maxCols: 4, maxCells: 200})).to.have.length(1);
      });

      it('leaves what it does not know to the other one, with its error', async () => {
        const csv = await read(Buffer.from('a;b'), {format: 'csv'});
        expect(rowsOf(csv)).to.deep.equal([[1, 'a', 'b']]);
        const cut = (await fileOf([[1]])).subarray(0, 900);
        const own = await errorOf(cut, {values: 'plain'});
        process.env.OXCEL_READER = 'js';
        const other = await errorOf(cut, {values: 'plain'});
        expect([own.code, own.message]).to.deep.equal([other.code, other.message]);
      });

      it('is not needed: without its file the other one reads', async () => {
        const file = await fileOf([[1]]);
        process.env.OXCEL_READER = path.join(folder(), 'no-program');
        expect(await read(file)).to.have.length(1);
        // it is next to the binary of the engine, and this folder has only that
        const dir = folder();
        delete process.env.OXCEL_READER;
        process.env.OXCEL_BINARY = path.join(dir, 'oxcel.node');
        const {findReader} = verquire('isolated/native');
        expect(findReader()).to.equal(undefined);
        const name = process.platform === 'win32' ? 'oxcel-rows.exe' : 'oxcel-rows';
        fs.copyFileSync(reader, path.join(dir, name));
        expect(findReader()).to.equal(path.join(dir, name));
      });

      it('that breaks is an error, and nobody reads the file once more', async function() {
        if (process.platform === 'win32') this.skip();
        const program = async (text, options) => {
          const file = path.join(folder(), 'program');
          fs.writeFileSync(file, `#!/bin/sh\n${text}\n`, {mode: 0o755});
          process.env.OXCEL_READER = file;
          return codeOf(await fileOf([[1]]), {values: 'plain', ...options});
        };
        expect(await program('exit 3')).to.equal('OXCEL_CRASHED');
        expect(await program('kill -SEGV $$')).to.equal('OXCEL_CRASHED');
        expect(await program('echo something that is no frame')).to.equal('OXCEL_CRASHED');
        expect(await program('exec sleep 60', {timeoutMs: 300})).to.equal('OXCEL_TIMEOUT');
      });

      describe('that a file has taken over', () => {
        const one = [2, '[1,"one","visible","worksheet"]'];
        const end = [5, 'null'];
        const rows = text => [9, text];
        // it does not end after them, so only the server can say that something is wrong
        const send = (frames, options) => {
          const dir = folder();
          const parts = frames.map(([kind, text]) => {
            const head = Buffer.alloc(5);
            head.writeUInt32LE(Buffer.byteLength(text), 0);
            head[4] = kind;
            return Buffer.concat([head, Buffer.from(text)]);
          });
          fs.writeFileSync(path.join(dir, 'frames'), Buffer.concat(parts));
          fs.writeFileSync(path.join(dir, 'program'), `#!/bin/sh\ncat '${dir}/frames'\nexec sleep 60\n`, {mode: 0o755});
          process.env.OXCEL_READER = path.join(dir, 'program');
          return all(Buffer.from('a'), {values: 'plain', timeoutMs: 20000, ...SMALL, ...options});
        };
        const codeFor = (frames, options) => send(frames, options).then(() => 'no error', error => error.code || error.message);

        before(function() {
          if (process.platform === 'win32') this.skip();
        });

        it('and sends what is right', async () => {
          const cells = '[null,1,"a",null,0,null,"#N/A",null,true]';
          const {sheets, noResult} = await send([one, rows(`[1,2,${cells},5,[null,2],[0,4,0,5],[0,6,0,7]]`), end]);
          expect(noResult).to.equal(1);
          expect(sheets.one[2].slice(0, 5)).to.deep.equal([null, 1, 'a', null, new Date(0)]);
          expect(sheets.one[2][5].getTime()).to.deep.equal(NaN);
          expect(sheets.one[2].slice(6)).to.deep.equal([{error: '#N/A'}, NaN, true]);
          expect(sheets.one[5]).to.deep.equal([null, 2]);
        });

        const wrong = {
          'no JSON': [one, rows('abc')],
          'the rows of the other child': [one, [3, '[0,1,[null,1]]']],
          'a kind that is not there': [one, [10, 'null']],
          'rows without a sheet': [rows('[0,1,[null,1],[],[]]')],
          'an object as a cell': [one, rows('[0,1,[null,{}],[],[]]')],
          'a list as a cell': [one, rows('[0,1,[null,[]],[],[]]')],
          'a list as a cell and one list less': [one, rows('[0,1,[null,[]],[]]')],
          'no lists of places': [one, rows('[0,1,[null,1]]')],
          'half a row': [one, rows('[0,1,[],[]]')],
          'no list': [one, rows('5')],
          'cells that are a text': [one, rows('[0,1,"abc",[],[]]')],
          'a row that comes twice': [one, rows('[0,2,[null,1],2,[null,1],[],[]]')],
          'a row that goes back': [one, rows('[0,2,[null,1],[],[]]'), rows('[0,1,[null,1],[],[]]')],
          'a row that is no number': [one, rows('[0,"1",[null,1],[],[]]')],
          'half a number of a row': [one, rows('[0,1.5,[null,1],[],[]]')],
          'a wrong count of formulas': [one, rows('[5,1,[null,1],[],[]]')],
          'a count that is no number': [one, rows('[null,1,[null,1],[],[]]')],
          'too many columns': [one, rows(`[0,1,[${Array(16386).fill(1)}],[],[]]`)],
          'too many rows': [one, rows(`[0,${Array.from({length: 1001}, (item, i) => `${i + 1},[1]`)},[],[]]`)],
          'too much in many rows': [one, rows(`[0,${Array.from({length: 20}, (item, i) => `${i + 1},[${Array(16000).fill('null')}]`)},[],[]]`)],
          'a date in a row that is not there': [one, rows('[0,1,[null,1],[1,1],[]]')],
          'a date in a row that is a name': [one, rows('[0,1,[null,1],["length",1],[]]')],
          'a date in a row that is a method': [one, rows('[0,1,[null,1],["map",1],[]]')],
          'a date in a column that is not there': [one, rows('[0,1,[null,1],[0,2],[]]')],
          'a date in a column that is a name': [one, rows('[0,1,[null,1],[0,"length"],[]]')],
          'a date in a column before the first': [one, rows('[0,1,[null,1],[0,-1],[]]')],
          'half a place of a date': [one, rows('[0,1,[null,1],[0],[]]')],
          'a date twice': [one, rows('[0,1,[null,1],[0,1,0,1],[]]')],
          'a date that is a text': [one, rows('[0,1,[null,"1"],[0,1],[]]')],
          'an error that is a number': [one, rows('[0,1,[null,1],[],[0,1]]')],
          'half a place of an error': [one, rows('[0,1,[null,"a"],[],[0]]')],
          'an error in a column that is not there': [one, rows('[0,1,[null,"a"],[],[0,2]]')],
          'an error twice': [one, rows('[0,1,[null,"a"],[],[0,1,0,1]]')],
          'an end that has something': [one, [5, '{}']],
          'a sheet of a type that has no rows': [[2, '[1,"one","visible","chartsheet"]']],
          'a sheet with more': [[2, '[1,"one","visible","worksheet",1]']],
          'a sheet without a name': [[2, '[1,5,"visible","worksheet"]']],
          'warnings after a sheet': [one, [6, '[]']],
          'that it does not know the file, but after a sheet': [one, [8, '"no"']],
          'warnings that are no list': [[6, '{}'], one],
          'an error without a text': [[4, '{"message":{}}']],
        };
        Object.entries(wrong).forEach(([name, frames]) => {
          it(`and sends ${name}`, async () => {
            expect(await codeFor(frames)).to.equal('OXCEL_CRASHED');
          });
        });

        it('and sends a frame that is too long, or lists without an end', async () => {
          expect(await codeFor([one, rows(`[0,1,[null,${'['.repeat(1e5)}${']'.repeat(1e5)}],[],[]]`)])).to.equal('OXCEL_CRASHED');
          expect(await codeFor([[2, ' '.repeat(5 * MB)]])).to.equal('OXCEL_CRASHED');
          expect(await codeFor([one, rows(`[0,1,[${'1,'.repeat(3 * MB)}1],[],[]]`)])).to.equal('OXCEL_CRASHED');
        });

        it('and sends more than the limits', async () => {
          const some = [one, rows('[0,1,[null,1,2],[],[]]'), [2, '[2,"two","visible","worksheet"]'], rows('[0,1,[null,1,2],[],[]]'), end];
          expect(await codeFor(some)).to.equal('no error');
          expect(await codeFor(some, {maxSheets: 2, maxCells: 4, maxCols: 2, maxRows: 1})).to.equal('no error');
          for (const limit of [{maxSheets: 1}, {maxCells: 1}, {maxCols: 1}, {maxRows: 0.5}, {maxResultMB: 0.00005}]) {
            expect(await codeFor(some, limit), JSON.stringify(limit)).to.equal('OXCEL_CRASHED');
          }
          // over many frames too, and never two times as much
          const many = [one, ...Array.from({length: 30}, (item, i) => rows(`[0,${i + 1},[null,1,"a long text"],[],[]]`)), end];
          expect(await codeFor(many, {maxCells: 60})).to.equal('no error');
          expect(await codeFor(many, {maxCells: 29})).to.equal('OXCEL_CRASHED');
          expect(await codeFor(many, {maxResultMB: 0.0005})).to.equal('OXCEL_CRASHED');
        });
      });
    });
  });

  describe('the process', () => {
    beforeEach(() => {
      process.env.OXCEL_CHILD = CHILD;
    });

    const look = async (options = {}) => {
      const {sheets} = await all(Buffer.from('do:look'), options);
      const [, env, argv, cwd, pid] = sheets.look[1];
      return {env: JSON.parse(env), argv: JSON.parse(argv), cwd, pid};
    };

    it('does not get the secrets of the server, and it is gone after the read', async () => {
      Object.assign(process.env, {DATABASE_URL: 'secret', NODE_OPTIONS: '', AWS_SECRET: 'secret', OXCEL_THREADS: '2', OXCEL_SOMETHING: 'secret'});
      const {env, argv, pid} = await look();
      expect(JSON.stringify(env)).not.to.include('secret');
      expect(env).to.have.property('OXCEL_THREADS', '2');
      expect(env).not.to.have.property('NODE_OPTIONS');
      expect(argv.slice(2)).to.have.length(2);
      expect(argv[2]).to.match(/^\d+$/);
      expect(argv[3]).to.equal(String(process.pid));
      expect(await ends(pid)).to.equal(true);
    });

    // Bun reads it without being asked
    it('does not read an .env', async () => {
      const dir = folder();
      fs.writeFileSync(path.join(dir, '.env'), 'IN_A_FILE=secret\n');
      fs.writeFileSync(path.join(dir, 'child.js'), `require(${JSON.stringify(CHILD)});\n`);
      process.env.OXCEL_CHILD = path.join(dir, 'child.js');
      const {env, cwd} = await look();
      expect(fs.realpathSync(cwd)).to.equal(fs.realpathSync(dir));
      expect(env).not.to.have.property('IN_A_FILE');
      expect(fs.readdirSync(dir).sort()).to.deep.equal(['.env', 'child.js']);
    });

    it('keeps OXCEL_MAX_UNPACKED_MB', async function() {
      // the original code has no limit
      if (!engine) this.skip();
      process.env.OXCEL_MAX_UNPACKED_MB = '1';
      const error = await errorOf(await withBomb(3 * MB));
      expect([error.code, /limit is 1 MB/.test(error.message)]).to.deep.equal(['OXCEL_MEMORY', true]);
    });

    // a script that is a server. It says the number of the child, and does `after`
    const server = (after, file = 'do:loop') => `
      const childProcess = require('child_process');
      const {spawn} = childProcess;
      childProcess.spawn = (...args) => {
        const child = spawn(...args);
        console.log(child.pid);
        ${after}
        return child;
      };
      const {readRows} = require(${JSON.stringify(ROOT)});
      (async () => {
        for await (const {rows} of readRows(Buffer.from(${JSON.stringify(file)}))) console.log(rows.length);
      })().catch(error => console.log(error.code));
    `;

    [['killed', 'SIGKILL'], ['stopped', 'SIGTERM']].forEach(([name, signal]) =>
      it(`ends if the server is ${name}, even in a loop`, async () => {
        const parent = spawn(process.execPath, ['-e', server('')], {stdio: ['ignore', 'pipe', 'inherit']});
        try {
          const pid = await new Promise(resolve => parent.stdout.once('data', data => resolve(+data)));
          await later(400);
          expect(isAlive(pid)).to.equal(true);
          parent.kill(signal);
          expect(await ends(pid)).to.equal(true);
        } finally {
          parent.kill('SIGKILL');
        }
      })
    );

    it('ends if the server ends by itself', async () => {
      const {stdout} = spawnSync(process.execPath, ['-e', server('setTimeout(() => process.exit(), 300);')], {encoding: 'utf8'});
      expect(await ends(+stdout)).to.equal(true);
    });

    it('ends if the server was gone before the code of the child was there', async () => {
      process.env.OXCEL_CHILD = LATE_CHILD;
      const script = server("child.stderr.once('data', () => process.kill(process.pid, 'SIGKILL'));");
      const {stdout} = spawnSync(process.execPath, ['-e', script], {encoding: 'utf8', timeout: 20000});
      expect(await ends(+stdout)).to.equal(true);
    });

    it('does not keep the server from its end', async () => {
      delete process.env.OXCEL_CHILD;
      const file = path.join(folder(), 'a.xlsx');
      fs.writeFileSync(file, await fileOf([[1], [2]]));
      const script = server('').replace(/Buffer\.from\([^)]*\)/, () => JSON.stringify(file));
      const {stdout, status} = spawnSync(process.execPath, ['-e', script], {encoding: 'utf8', timeout: 10000});
      expect([status, stdout.trim().split('\n').pop()]).to.deep.equal([0, '2']);
    });
  });

  it('has a warning if the system refuses the second limit of the memory', async function() {
    if (!isRust) this.skip();
    const {platform} = process;
    const real = process.env.OXCEL_BINARY || path.join(ROOT, `native/oxcel.${verquire('engine/platform')()}.node`);
    const binary = path.join(folder(), 'binary.js');
    const other = `const real = require(${JSON.stringify(path.resolve(real))});
      module.exports = Object.assign(Object.create(real), real, {confine: (...args) => real.confine(...args) && false});`;
    fs.writeFileSync(binary, other);
    const file = await fileOf([[1]]);
    const featuresOf = async source => {
      const {warnings} = await listSheets(file);
      for await (const block of readRows(...source)) expect(block.warnings.slice(0, warnings.length)).to.deep.equal(warnings);
      return warnings.map(({feature}) => feature);
    };
    const csv = [Buffer.from('1,2'), {format: 'csv'}];
    for (const source of [[file], csv]) expect(await featuresOf(source), platform).to.deep.equal([]);
    process.env.OXCEL_BINARY = binary;
    for (const source of [[file], csv]) expect(await featuresOf(source)).to.deep.equal(['memory']);
  });

  it('works in a server that is bundled, on another machine', function() {
    if (!process.versions.bun || !isRust) this.skip();
    this.timeout(60000);
    const dir = folder();
    const run = (...args) => {
      const {stdout, stderr} = spawnSync(process.execPath, args, {encoding: 'utf8', cwd: dir, env: process.env});
      return stdout + stderr;
    };
    fs.writeFileSync(
      path.join(dir, 'server.js'),
      `const {readRows} = require(${JSON.stringify(ROOT)});
      (async () => {
        for await (const {rows} of readRows(Buffer.from('a,b\\n1,2\\n'), {format: 'csv'})) console.log('rows', rows.length);
      })().catch(error => console.log(error.code));`
    );
    run('build', 'server.js', path.join(ROOT, 'lib/isolated/oxcel-child.js'), '--target=bun', '--outdir=out', '--entry-naming=[name].[ext]');
    // Bun writes the folder of each file into the bundle
    const moved = fs.readFileSync(path.join(dir, 'out/server.js'), 'utf8').split(JSON.stringify(path.join(ROOT, 'lib/isolated')));
    expect(moved.length).to.be.above(1);
    fs.writeFileSync(path.join(dir, 'out/server.js'), moved.join('"/not/here"'));
    process.env.OXCEL_BINARY = process.env.OXCEL_BINARY || path.join(ROOT, `native/oxcel.${verquire('engine/platform')()}.node`);
    expect(run('out/server.js').trim()).to.equal('rows 2');
    fs.renameSync(path.join(dir, 'out/oxcel-child.js'), path.join(dir, 'child.js'));
    expect(run('out/server.js').trim()).to.equal('OXCEL_NOT_STARTED');
    process.env.OXCEL_CHILD = path.join(dir, 'child.js');
    expect(run('out/server.js').trim()).to.equal('rows 2');
  });

  describe('the caller', () => {
    // as an async generator
    ['plain', 'cell'].forEach(kind => {
      describe(`has an iterator (${kind === 'plain' ? 'plain values' : 'values of cells'}) that`, () => {
        const options = {...SMALL, maxProcesses: 1, ...(kind === 'plain' && {values: 'plain'})};
        const rowsOf = names => {
          const workbook = new ExcelJS.Workbook();
          names.forEach(name => workbook.addWorksheet(name).addRow([name]));
          return workbook.xlsx.writeBuffer().then(Buffer.from);
        };
        const over = {value: undefined, done: true};
        // with one process at a time this waits for ever if somebody still has the place
        const isFree = async file => expect(Object.keys((await all(file, options)).sheets)).to.have.length(3);

        it('has what each async iterator has', () => {
          const iterator = readRows(Buffer.from('a'), options);
          expect(iterator[Symbol.asyncIterator]()).to.equal(iterator);
          const generator = (async function*() {
            yield 1;
          })();
          if (Symbol.asyncDispose) expect(typeof iterator[Symbol.asyncDispose]).to.equal(typeof generator[Symbol.asyncDispose]);
        });

        it('answers one call after the other', async () => {
          const file = await rowsOf(['a', 'b', 'c']);
          const iterator = readRows(file, options);
          const results = await Promise.all([iterator.next(), iterator.next(), iterator.next(), iterator.next(), iterator.next()]);
          expect(results.map(({value, done}) => (done ? value : value.sheet.name))).to.deep.equal(['a', 'b', 'c', undefined, undefined]);
          // one more comes when the first has its answer, and the second waits
          const other = readRows(file, options);
          const third = [];
          const first = other.next().then(() => third.push(other.next()));
          const second = other.next();
          await first;
          expect((await second).value.sheet.name).to.equal('b');
          expect((await third[0]).value.sheet.name).to.equal('c');
          expect(await other.return(5)).to.deep.equal({value: 5, done: true});
          await isFree(file);
        });

        it('ends before it began, and in the middle', async () => {
          const file = await rowsOf(['a', 'b', 'c']);
          const early = readRows(file, options);
          expect(await early.return()).to.deep.equal(over);
          expect(await early.next()).to.deep.equal(over);
          const middle = readRows(file, options);
          expect((await middle.next()).value.sheet.name).to.equal('a');
          const [next, ended] = await Promise.all([middle.next(), middle.return()]);
          expect([next.value.sheet.name, ended]).to.deep.equal(['b', over]);
          expect(await middle.next()).to.deep.equal(over);
          const thrown = readRows(file, options);
          await thrown.next();
          const problem = new Error('of the caller');
          expect(await thrown.throw(problem).catch(error => error)).to.equal(problem);
          expect(await thrown.next()).to.deep.equal(over);
          await isFree(file);
        });

        it('has nothing more after an error', async () => {
          const broken = readRows(Buffer.from('PK no file'), options);
          const error = await broken.next().catch(problem => problem);
          expect(error.code).to.equal('OXCEL_INVALID_FILE');
          expect(await broken.next()).to.deep.equal(over);
          await isFree(await rowsOf(['a', 'b', 'c']));
        });
      });
    });

    let file;
    before(async () => {
      const rows = [];
      for (let i = 0; i < 30000; i++) rows.push([i, `text ${i}`]);
      file = await fileOf(rows);
    });

    // the numbers of the children that this process starts
    const childrenOf = async work => {
      const childProcess = require('child_process');
      const {ChildProcess} = childProcess;
      const {kill} = ChildProcess.prototype;
      const pids = new Set();
      ChildProcess.prototype.kill = function(...args) {
        pids.add(this.pid);
        return kill.apply(this, args);
      };
      try {
        await work();
      } finally {
        ChildProcess.prototype.kill = kill;
      }
      return [...pids];
    };

    it('may leave the loop, and the process ends at once', async () => {
      const pids = await childrenOf(async () => {
        for await (const {rows} of readRows(file)) if (rows.length) break;
      });
      expect(pids).to.have.length(1);
      // `break` waits for it
      expect(isAlive(pids[0])).to.equal(false);
    });

    it('may break in the loop, and the process ends at once', async () => {
      const pids = await childrenOf(async () => {
        try {
          for await (const {rows} of readRows(file)) if (rows.length) throw new Error('of the caller');
        } catch (error) {
          expect(error.message).to.equal('of the caller');
        }
      });
      expect(isAlive(pids[0])).to.equal(false);
    });

    it('may stop it with a signal: before, while it reads and between two blocks', async () => {
      const reason = new Error('enough');
      const stopped = new AbortController();
      stopped.abort(reason);
      expect(await errorOf(file, {signal: stopped.signal})).to.equal(reason);

      process.env.OXCEL_CHILD = CHILD;
      const reading = new AbortController();
      setTimeout(() => reading.abort(), 200);
      expect((await errorOf(Buffer.from('do:loop'), {signal: reading.signal})).name).to.equal('AbortError');
      delete process.env.OXCEL_CHILD;

      const between = new AbortController();
      let blocks = 0;
      const error = await (async () => {
        for await (const {rows} of readRows(file, {signal: between.signal})) {
          blocks += rows.length ? 1 : 0;
          between.abort(reason);
        }
        return undefined;
      })().catch(e => e);
      expect([error, blocks]).to.deep.equal([reason, 1]);
    });

    it('may take its time with the rows', async () => {
      let count = 0;
      for await (const {rows} of readRows(file, {timeoutMs: 4000})) {
        count += rows.length;
        if (count <= 4000) await later(1300);
      }
      expect(count).to.equal(30000);
    });

    it('waits for a place, for so long', async () => {
      process.env.OXCEL_CHILD = CHILD;
      const loop = Buffer.from('do:loop');
      const first = codeOf(loop, {maxProcesses: 1, timeoutMs: 1000});
      const busy = codeOf(loop, {maxProcesses: 1, timeoutMs: 300});
      const controller = new AbortController();
      setTimeout(() => controller.abort(new Error('enough')), 100);
      const gone = errorOf(loop, {maxProcesses: 1, signal: controller.signal});
      const next = all(file, {maxProcesses: 1, timeoutMs: 10000});
      expect((await gone).message).to.equal('enough');
      expect(await busy).to.equal('OXCEL_BUSY');
      expect(await first).to.equal('OXCEL_TIMEOUT');
      expect(Object.keys((await next).sheets.one)).to.have.length(30000);
    });

    it('may ask for many at the same time', async () => {
      const small = await fileOf([[7]]);
      const results = await Promise.all(Array.from({length: 8}, () => all(small, {maxProcesses: 3})));
      results.forEach(({sheets}) => expect(sheets.one[1][1]).to.equal(7));
    });
  });
});
