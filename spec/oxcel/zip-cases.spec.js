// What had JSZip before, with the library as it is here, and with one that has only its `dependencies`
const {spawnSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const cases = require('./zip-cases');
const {fileOf} = require('./files');

const ExcelJS = verquire('exceljs');
const engines = verquire('engine');
const root = path.join(__dirname, '../..');

describe('what the engines leave to zip-reader.js and zip-builder.js', () => {
  // an engine that is alone leaves nothing to others. The last test has all of it for these too
  const isAlone = !!engines.engine && engines.strict;
  Object.keys(cases).forEach(name => (isAlone ? it.skip : it)(name, () => cases[name](ExcelJS)));

  (isAlone ? it : it.skip)('but an engine that is alone says it', async () => {
    const error = await fileOf(() => {}, {zip: {comment: 'x'}}).catch(e => e);
    expect(error.message).to.equal('no engine can write this');
  });

  it('all of it without the packages of the tests', () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-only-'));
    try {
      const {dependencies = {}} = require('../../package.json');
      ['lib', 'excel.js', 'package.json'].forEach(name => fs.cpSync(path.join(root, name), path.join(folder, name), {recursive: true}));
      fs.mkdirSync(path.join(folder, 'node_modules'));
      const link = name => fs.symlinkSync(fs.realpathSync(path.join(root, 'node_modules', name)), path.join(folder, 'node_modules', name), 'junction');
      Object.keys(dependencies).forEach(link);
      const built = path.join(root, `native/oxcel.${require('../../lib/engine/platform')()}.node`);
      const env = {...process.env};
      // the engine that is chosen, and what it leaves to others
      if (env.OXCEL_ENGINE !== 'legacy') env.OXCEL_ENGINE = '';
      if (!env.OXCEL_BINARY && fs.existsSync(built)) env.OXCEL_BINARY = built;
      const {stdout, stderr} = spawnSync(process.execPath, [path.join(__dirname, '../utils/only-dependencies.js'), folder], {encoding: 'utf8', env});
      expect(stdout, stderr).to.match(/^\{/);
      const {count, failed} = JSON.parse(stdout);
      expect(failed).to.deep.equal([]);
      expect(count).to.equal(Object.keys(cases).length);
    } finally {
      fs.rmSync(folder, {recursive: true, force: true});
    }
  });

  it('a text with a character of two parts in each place is whole', async () => {
    const text = '😀'.repeat(20000);
    const options = isAlone ? {} : {zip: {comment: 'x'}};
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await fileOf(ws => (ws.getCell('A1').value = `a${text}`), options));
    expect(workbook.getWorksheet('S').getCell('A1').value === `a${text}`).to.equal(true);
  });
});
