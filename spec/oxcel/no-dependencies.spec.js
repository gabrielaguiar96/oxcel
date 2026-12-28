const fs = require('fs');
const {builtinModules} = require('module');
const path = require('path');

const root = path.join(__dirname, '../..');
const filesOf = folder =>
  fs.readdirSync(folder, {withFileTypes: true}).flatMap(entry => {
    const file = path.join(folder, entry.name);
    return entry.isDirectory() ? filesOf(file) : [file];
  });

describe('Dependencies', () => {
  it('there are none in package.json', () => {
    const {dependencies, peerDependencies} = require('../../package.json');
    expect(dependencies || {}).to.deep.equal({});
    expect(peerDependencies || {}).to.deep.equal({});
  });

  it('the library asks only for itself and for Node', () => {
    // what is in this one gets to the files in dist/
    const files = filesOf(path.join(root, 'lib')).filter(file => file.endsWith('.js') && !file.endsWith('exceljs.browser.js'));
    expect(files.length).to.be.above(100);
    const others = files.flatMap(file =>
      Array.from(fs.readFileSync(file, 'utf8').matchAll(/\brequire(?:\.resolve)?\(\s*(['"`])([^'"`]+)\1/g), ([, , name]) => name)
        .filter(name => !name.startsWith('.') && !builtinModules.includes(name.replace(/^node:/, '')))
        .map(name => `${path.relative(root, file)}: ${name}`)
    );
    expect(others).to.deep.equal([]);
  });
});
