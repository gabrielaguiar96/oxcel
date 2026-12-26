/* eslint-disable max-classes-per-file */
// Things that people do with ExcelJS and that were different here once.
const {execFileSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const JSZip = require('jszip');
const Original = require('exceljs-original');
const {parts} = require('./oracle');
const {withoutKnownChanges} = require('./known-changes');
const x = require('./package');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');
const platform = verquire('engine/platform');

const ROOT = path.join(__dirname, '../..');
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';

const abc = async () => {
  const wb = new Original.Workbook();
  wb.addWorksheet('a').addRows([['a'], ['b'], ['c']]);
  return wb.xlsx.writeBuffer();
};

const withSheet = async (sheetData, others = {}) => {
  const zip = await JSZip.loadAsync(await abc());
  zip.file('xl/worksheets/sheet1.xml', `<worksheet ${MAIN}>${sheetData}</worksheet>`);
  Object.keys(others).forEach(name => zip.file(name, others[name]));
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

const load = async (lib, buffer, options) => {
  const wb = new lib.Workbook();
  await wb.xlsx.load(buffer, options);
  return wb;
};

const attempt = async work => {
  try {
    return await work();
  } catch (error) {
    return `error: ${error.message}`;
  }
};

const sheetXml = async wb => withoutKnownChanges('xl/worksheets/sheet1.xml', await parts(await wb.xlsx.writeBuffer()));

// `work` gets a library and gives something to compare
const same = async work => {
  const expected = await attempt(() => work(Original));
  expect(JSON.stringify(await attempt(() => work(ExcelJS)))).to.equal(JSON.stringify(expected));
  return expected;
};

const withChart = () =>
  x.build({
    sheets: [{name: 'Data', drawing: '../drawings/drawing1.xml'}],
    parts: {
      'xl/drawings/drawing1.xml': [x.drawing(x.anchor([3, 1], x.chartFrame(2, 'rId1'))), x.types.drawing],
      'xl/drawings/_rels/drawing1.xml.rels': x.rels({rId1: ['chart', '../charts/chart1.xml']}),
      'xl/charts/chart1.xml': [x.chart(), x.types.chart],
    },
  });

describe('the same as ExcelJS', function() {
  this.timeout(30000);
  const {strict} = engines;
  before(() => {
    engines.strict = false;
  });
  after(() => {
    engines.strict = strict;
  });

  it('finds a row of a file by a number in a string', async () => {
    const buffer = await abc();
    await same(async lib => {
      const wb = await load(lib, buffer);
      const [ws] = wb.worksheets;
      ws.getRow('2').getCell(2).value = 'edited';
      return [ws.findRow('3').values, ws.getSheetValues(), await sheetXml(wb)];
    });
  });

  it('reads a sheetData tag with any white space', async () => {
    for (const space of ['\n', '\t', '\r\n', ' ']) {
      const buffer = await withSheet(`<sheetData${space}><row r="1"><c r="A1"><v>1</v></c></row></sheetData>`);
      const expected = await same(async lib => (await load(lib, buffer)).worksheets[0].getSheetValues());
      expect(expected[1][1]).to.equal(1);
    }
  });

  const SHARED = {
    'a clone before its master':
      '<row r="1"><c r="B1"><f t="shared" si="0"/><v>2</v></c></row><row r="2"><c r="B2"><f t="shared" ref="B1:B3" si="0">A2+1</f><v>3</v></c></row>',
    'a master with an empty value':
      '<row r="1"><c r="B1"><f t="shared" ref="B1:B3" si="0">A1+1</f><v/></c></row><row r="2"><c r="B2"><f t="shared" si="0"/></c></row><row r="3"><c r="B3"><f t="shared" si="0"/></c></row>',
    'two masters with the same number':
      '<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">A1+1</f></c></row><row r="2"><c r="B2"><f t="shared" si="0"/></c></row><row r="3"><c r="B3"><f t="shared" ref="B3:B4" si="0">A3+2</f></c></row><row r="4"><c r="B4"><f t="shared" si="0"/></c></row>',
  };
  Object.keys(SHARED).forEach(name => {
    [1, 2, 3].forEach(first => {
      it(`keeps shared formulas: ${name}, row ${first} first`, async () => {
        const buffer = await withSheet(`<sheetData>${SHARED[name]}</sheetData>`);
        await same(async lib => {
          const wb = await load(lib, buffer);
          const [ws] = wb.worksheets;
          const seen = ws.getRow(first).getCell(2).value;
          return [seen, ws.getSheetValues(), await sheetXml(wb)];
        });
      });
    });
  });

  it('writes one file for each name', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('a');
    ws.addTable({name: 'T', ref: 'A1', columns: [{name: 'x'}], rows: [[1]]});
    wb.addWorksheet('b').model = {...ws.model, name: 'b'};
    const buffer = await wb.xlsx.writeBuffer();
    // eslint-disable-next-line no-control-regex
    const names = buffer.toString('latin1').match(/PK\x01\x02[^]{42}[\w/.[\]]+/g).map(entry => entry.slice(46));
    expect(new Set(names).size).to.equal(names.length);
  });

  it('does not bring back columns that the user took away', () =>
    same(lib => {
      const ws = new lib.Workbook().addWorksheet('a');
      ws.addRow(['a', 'b', 'c']);
      ws.columns = [{key: 'k'}];
      ws.getRow(1).eachCell(() => {});
      return ws.columns.length;
    }));

  it('takes any limit', async () => {
    const buffer = await abc();
    for (const options of [
      {maxRows: '1000'},
      {maxRows: '2'},
      {maxRows: -1},
      {maxRows: 2 ** 32 + 1},
      {maxRows: 2.5},
      {maxRows: 2},
      {maxRows: 0},
      {maxCols: null},
      {ignoreNodes: ['sheetData'], maxRows: 1},
    ]) {
      await same(async lib => (await load(lib, buffer, options)).worksheets[0].getSheetValues());
    }
  });

  it('has live models', () =>
    same(lib => {
      const ws = new lib.Workbook().addWorksheet('a');
      ws.addRow([1, 'x', new Date(0), {formula: 'A1', result: 2}]);
      const text = JSON.stringify(ws.model);
      ws.model.rows[0].cells[0].value = 77;
      ws.model.rows[0].cells[1].style.font = {bold: true};
      return [text, ws.getCell('A1').value, ws.getCell('B1').font];
    }));

  it('writes the model of a class of the user', () =>
    same(lib => {
      class Hidden extends lib.Workbook {
        get model() {
          const {model} = this.real || (this.real = Object.create(lib.Workbook.prototype, Object.getOwnPropertyDescriptors(this)));
          model.worksheets[0].rows[0].cells[0].value = '***';
          return model;
        }
      }
      const wb = new Hidden();
      wb.addWorksheet('a').addRow(['secret']);
      return wb.xlsx.writeBuffer().then(buffer => load(Original, buffer)).then(copy => copy.worksheets[0].getSheetValues());
    }));

  it('uses the write of the user', () =>
    same(async lib => {
      const wb = new lib.Workbook();
      const {write} = wb.xlsx;
      let calls = 0;
      wb.xlsx.write = function(...args) {
        calls++;
        return write.apply(this, args);
      };
      wb.addWorksheet('a');
      await wb.xlsx.writeBuffer();
      return calls;
    }));

  it('writes styles that are not plain objects', () =>
    same(async lib => {
      class Bold {
        get bold() {
          return true;
        }
      }
      const wb = new lib.Workbook();
      wb.created = wb.modified = new Date(0);
      const ws = wb.addWorksheet('a');
      ws.addRow([1, 2, 3, 4, 5]);
      ws.getCell('A1').font = {};
      ws.getCell('B1').font = new Bold();
      ws.getCell('C1').font = Object.create({bold: true});
      const circular = {bold: true};
      circular.self = circular;
      ws.getCell('D1').font = circular;
      ws.getCell('E1').font = {size: BigInt(12)};
      const all = await parts(await wb.xlsx.writeBuffer());
      return [all['xl/styles.xml'].toString(), all['xl/worksheets/sheet1.xml'].toString()];
    }));

  it('says no to a bad address', async () => {
    for (const number of [-1, 1.5, NaN, undefined, 0]) {
      await same(lib => {
        const ws = new lib.Workbook().addWorksheet('a');
        ws.getRow(number).values = ['x'];
        return 'no error';
      });
    }
    const expected = await same(lib => {
      new lib.Workbook().addWorksheet('a').addRow(new Array(16385).fill(1));
      return 'no error';
    });
    expect(expected).to.match(/^error/);
  });

  // in another process: the limit is for the whole process
  const run = (code, env, input = '') =>
    execFileSync(process.execPath, ['-e', code], {
      input,
      cwd: ROOT,
      env: {...process.env, ...env},
      encoding: 'utf8',
    }).trim();

  it('gives an error for a file that needs too much memory', async () => {
    const zip = new JSZip();
    // 60 MB of nothing in 60 KB
    for (let i = 0; i < 3; i++) zip.file(`xl/worksheets/sheet${i + 1}.xml`, Buffer.alloc(20e6, ' '));
    const bomb = await zip.generateAsync({type: 'base64', compression: 'DEFLATE'});
    // the second one goes to the original code, that has the same limit
    const strange = await zip.generateAsync({type: 'base64', compression: 'DEFLATE', comment: 'PK\x05\x06'});
    const code = `
      const {Workbook} = require('./lib/exceljs.nodejs');
      const before = process.memoryUsage().rss;
      const read = text => new Workbook().xlsx.load(text, {base64: true}).then(() => 'read', error => error.message);
      Promise.all(JSON.parse(require('fs').readFileSync(0, 'utf8')).map(read)).then(seen => {
        console.log(JSON.stringify({seen, grown: (process.memoryUsage().rss - before) / 1e6}));
      });`;
    const {seen, grown} = JSON.parse(run(code, {OXCEL_MAX_UNPACKED_MB: '40'}, JSON.stringify([bomb, strange])));
    if (engines.engine) {
      seen.forEach(message => expect(message).to.match(/58 MB more when unpacked, and the limit is 40 MB/));
      expect(grown).to.be.below(40);
    }
  });

  it('does not count what was packed before', async () => {
    const wb = new ExcelJS.Workbook();
    const buffer = require('crypto').randomBytes(3e6);
    wb.addWorksheet('a').addImage(wb.addImage({buffer, extension: 'png'}), 'A1:B2');
    const {OXCEL_MAX_UNPACKED_MB: before} = process.env;
    process.env.OXCEL_MAX_UNPACKED_MB = '1';
    try {
      const copy = await load(ExcelJS, await wb.xlsx.writeBuffer());
      expect(copy.model.media[0].buffer.equals(buffer)).to.equal(true);
    } finally {
      if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
      else process.env.OXCEL_MAX_UNPACKED_MB = before;
    }
  });

  it('stops at the size that the zip says', async () => {
    const zip = await JSZip.loadAsync(await abc());
    const size = 200e6;
    zip.file('xl/worksheets/sheet1.xml', Buffer.alloc(size, ' '));
    const bomb = await zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
    // it says 100 bytes in both headers
    const real = Buffer.alloc(4);
    real.writeUInt32LE(size);
    for (let at = bomb.indexOf(real); at >= 0; at = bomb.indexOf(real, at)) bomb.writeUInt32LE(100, at);
    const code = `
      const {Workbook} = require('./lib/exceljs.nodejs');
      // KB, but bytes in Node 18 on a Mac
      const peak = () => process.resourceUsage().maxRSS / (process.resourceUsage().maxRSS > 1e7 ? 1e6 : 1e3);
      const before = peak();
      new Workbook().xlsx.load(require('fs').readFileSync(0)).then(() => 'read', error => error.message).then(message => {
        console.log(JSON.stringify({message, grown: peak() - before}));
      });`;
    const {message, grown} = JSON.parse(run(code, {}, bomb));
    expect(message).to.contain('Bug : uncompressed data size mismatch');
    // about 200 with only the original code
    if (engines.engine) expect(grown).to.be.below(40);
  });

  it('stops at the size that the zip says for a list that the parts need', async () => {
    const zip = await JSZip.loadAsync(await withChart());
    const size = 200e6;
    zip.file('[Content_Types].xml', Buffer.alloc(size, ' '));
    const bomb = await zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
    // it says 100 bytes in both headers
    const real = Buffer.alloc(4);
    real.writeUInt32LE(size);
    for (let at = bomb.indexOf(real); at >= 0; at = bomb.indexOf(real, at)) bomb.writeUInt32LE(100, at);
    const code = `
      const {Workbook} = require('./lib/exceljs.nodejs');
      // KB, but bytes in Node 18 on a Mac
      const peak = () => process.resourceUsage().maxRSS / (process.resourceUsage().maxRSS > 1e7 ? 1e6 : 1e3);
      const before = peak();
      new Workbook().xlsx.load(require('fs').readFileSync(0)).then(() => 'read', error => error.message).then(message => {
        console.log(JSON.stringify({message, grown: peak() - before}));
      });`;
    const {message, grown} = JSON.parse(run(code, {}, bomb));
    expect(message).to.equal('read');
    // about 200 with only the original code
    if (engines.engine) expect(grown).to.be.below(40);
  });

  it('works with one thread', () => {
    const code = `
      const {Workbook} = require('./lib/exceljs.nodejs');
      const wb = new Workbook();
      wb.addWorksheet('a').addRows(Array.from({length: 3000}, (_, i) => [i, 'ação ' + i, '😀' + i]));
      wb.xlsx.writeBuffer().then(b => new Workbook().xlsx.load(b)).then(copy => {
        console.log(JSON.stringify(copy.worksheets[0].getRow(3000).values));
      });`;
    expect(run(code, {OXCEL_THREADS: '1'})).to.equal('[null,2999,"ação 2999","😀2999"]');
  });

  it('loads the binary that OXCEL_BINARY says, or fails', () => {
    const code = 'process.stdout.write(String((require("./lib/engine").engine || {}).name))';
    const file = path.join(os.tmpdir(), `oxcel-${process.pid}.node`);
    fs.copyFileSync(path.join(__dirname, `../../native/oxcel.${platform()}.node`), file);
    try {
      expect(run(code, {OXCEL_ENGINE: '', OXCEL_BINARY: file})).to.equal('rust');
    } finally {
      fs.unlinkSync(file);
    }
    expect(() => run(code, {OXCEL_ENGINE: '', OXCEL_BINARY: file})).to.throw();
  });
});
