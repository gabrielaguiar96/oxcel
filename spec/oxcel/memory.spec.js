// What a workbook leaves behind when nobody uses it any more
const {spawnSync} = require('child_process');
const path = require('path');
const {load, fileOf} = require('./files');

const CHILD = path.join(__dirname, '../utils/young-child.js');
const {engine} = verquire('engine');
// Without the native engine, the zlib of Node leaves something behind too. Bun has other collections,
// and the V8 of Node 18, 20 and 22 keeps some of these until the full one, with older versions of oxcel too
const isMeasured = !process.versions.bun && parseInt(process.versions.node, 10) >= 24 && !!engine && engine.name === 'rust';

describe('a workbook that nobody uses any more', () => {
  // V8 cleans the new objects often and quickly, and all the others seldom. A new object that an old one has is
  // kept until then, and copied each time: a program that reads many files was up to twice as slow with it.
  // So it is with a function or a getter that an object gets after it is made, and with a Map of the program
  ['sheets', 'tables', 'names', 'innerLinks', 'validations'].forEach(name =>
    (isMeasured ? it : it.skip)(`is gone with the new objects: ${name}`, () => {
      // so much room that no collection comes in the middle of a reading
      const {stdout, stderr} = spawnSync(
        process.execPath,
        ['--expose-gc', '--min-semi-space-size=64', '--max-semi-space-size=64', CHILD, name],
        {encoding: 'utf8'}
      );
      expect(stdout, stderr).to.match(/^\{/);
      const {left, size} = JSON.parse(stdout);
      expect(left, `${left} MB of ${size}`).to.be.below(size / 2);
    })
  );
});

describe('the same file, read many times at once', () => {
  it('gives the same each time', async () => {
    const file = await fileOf((ws, wb) => {
      ws.addRow(['a', 1.5, {formula: 'B1*2', result: 3}]);
      ws.addTable({name: 'T', ref: 'A5', columns: [{name: 'x'}, {name: 'y'}], rows: [[1, 2], [3, 4]]});
      ws.getCell('A9').value = {text: 'link', hyperlink: '#S!A1'};
      ws.getCell('B1').dataValidation = {type: 'whole', operator: 'between', formulae: [1, 2]};
      for (let i = 0; i < 20; i++) wb.addWorksheet(`Sheet ${i}`).addRow([i]);
    });
    const textOf = workbook => JSON.stringify({...workbook.model, created: 0, modified: 0});
    const first = textOf(await load(file));
    const others = await Promise.all(Array.from({length: 6}, (_, i) => new Promise(resolve => setTimeout(resolve, i)).then(() => load(file))));
    others.forEach(workbook => expect(textOf(workbook)).to.equal(first));
  });
});
