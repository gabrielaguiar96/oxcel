const {spawnSync} = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {expect} = require('chai');

const ROOT = path.join(__dirname, '../..');
// a system without a binary
const OTHER = "Object.defineProperty(process, 'arch', {value: 'riscv64'});";

// `ExcelJS.engine` in a new process
const engineOf = (env, before = '') => {
  const script = `${before}
    const {engine} = require(${JSON.stringify(ROOT)});
    const name = require(${JSON.stringify(path.join(ROOT, 'lib/engine/platform'))})();
    console.log(JSON.stringify({engine, name, isFrozen: Object.isFrozen(engine)}));`;
  const all = {...process.env, ...env};
  Object.keys(all).forEach(name => all[name] === undefined && delete all[name]);
  const {stdout, stderr} = spawnSync(process.execPath, ['-e', script], {encoding: 'utf8', env: all});
  // it says nothing by itself
  expect(stderr).to.equal('');
  return JSON.parse(stdout);
};
const AUTO = {OXCEL_ENGINE: undefined, OXCEL_BINARY: undefined};

describe('ExcelJS.engine', () => {
  it('says which engine the user wants', () => {
    ['js', 'legacy'].forEach(name =>
      expect(engineOf({...AUTO, OXCEL_ENGINE: name}).engine).to.deep.equal({name, reason: `OXCEL_ENGINE is ${name}`})
    );
  });

  it('is the one that works', () => {
    const {name, reason} = engineOf(AUTO).engine;
    const isBuilt = fs.existsSync(path.join(ROOT, `native/oxcel.${require('../../lib/engine/platform')()}.node`));
    if (isBuilt) expect([name, reason]).to.deep.equal(['rust', undefined]);
    else expect(name).to.equal('js');
  });

  it('says why it is not the one of Rust', () => {
    const {engine, name, isFrozen} = engineOf(AUTO, OTHER);
    expect(name).to.include('riscv64');
    expect(engine).to.deep.equal({name: 'js', reason: `The package oxcel-${name}, with the Rust engine for this system, is not there`});
    expect(isFrozen).to.equal(true);
  });

  it('says why a binary does not load', () => {
    const {name} = engineOf(AUTO, OTHER);
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-engine-'));
    fs.mkdirSync(path.join(dir, `oxcel-${name}`));
    fs.writeFileSync(path.join(dir, `oxcel-${name}`, 'index.js'), "throw new Error('needs GLIBC_2.99\\nand more');");
    const {engine} = engineOf({...AUTO, NODE_PATH: dir}, OTHER);
    expect(engine).to.deep.equal({name: 'js', reason: `The Rust engine for ${name} did not load: needs GLIBC_2.99`});
  });
});
