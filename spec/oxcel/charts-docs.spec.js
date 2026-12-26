// The examples of the documentation about charts, as they are there
const fs = require('fs');
const path = require('path');
const {PassThrough} = require('stream');
const {ExcelJS} = require('./files');
const {problemsOf} = require('./chart-rules');
const x = require('./package');

const root = path.join(__dirname, '../..');
const read = name => fs.readFileSync(path.join(root, name), 'utf8');
const examplesOf = (text, title) => {
  const start = text.indexOf(`\n## ${title}`);
  const part = text.slice(start, text.indexOf('\n## ', start + 5));
  return [...part.matchAll(/```(?:javascript|js)\n([\s\S]*?)```/g)].map(([, code]) => code);
};

const run = (code, names) => {
  // eslint-disable-next-line no-new-func
  const go = new Function(...Object.keys(names), `return (async () => {${code}})()`);
  return go(...Object.values(names));
};
const chartsOf = async buffer => {
  const file = await x.check(buffer);
  const names = file.names.filter(name => /^xl\/charts\//.test(name));
  names.forEach(name => expect(problemsOf(file.text(name)), name).to.deep.equal([]));
  return names.map(name => file.text(name));
};

// what the examples are about
const makeBook = () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  sheet.addRow(['Month', 'Sales', 'Costs', 'Margin']);
  for (let month = 0; month < 12; month++) {
    const [sales, costs] = [100 + ((month * 13) % 70), 60 + ((month * 7) % 40)];
    sheet.addRow([new Date(Date.UTC(2026, month, 1)), sales, costs, {formula: `1-C${month + 2}/B${month + 2}`, result: 1 - (costs / sales)}]);
  }
  sheet.getColumn(1).numFmt = 'mmm yy';
  sheet.getColumn(4).numFmt = '0%';
  sheet.addTable({
    name: 'Clients',
    ref: 'A16',
    columns: [{name: 'Client'}, {name: 'Total'}],
    rows: [['Ana', 10], ['Bia', 20], ['Caio', 15], ['Davi', 5]],
  });
  workbook.addWorksheet('Prices').addRows([
    ['Day', 'Volume', 'Open', 'High', 'Low', 'Close'],
    ['Mon', 1000, 50, 58, 48, 55],
    ['Tue', 1500, 55, 57, 45, 47],
    ['Wed', 1200, 47, 54, 46, 53],
    ['Thu', 900, 53, 60, 52, 59],
    ['Fri', 1700, 59, 61, 51, 52],
  ]);
  return {workbook, sheet};
};

describe('the documentation of charts', () => {
  const examples = examplesOf(read('docs/exceljs.md'), 'Charts[');

  it('has examples that make good files', async () => {
    const {workbook, sheet} = makeBook();
    const normal = examples.filter(code => !code.includes('WorkbookWriter'));
    expect(normal.length).to.equal(10);
    const said = [];
    let count = 0;
    for (const code of normal) {
      await run(code, {ExcelJS, workbook, sheet});
      if (code.includes('sheet.addChart(') && !code.includes('sheet.removeChart(')) count++;
      expect(sheet.getCharts().length).to.equal(count);
    }
    const buffer = await workbook.xlsx.writeBuffer();
    // and one in a sheet of its own
    expect((await chartsOf(buffer)).length).to.equal(8);
    const again = new ExcelJS.Workbook();
    await again.xlsx.load(buffer);
    await run(normal.find(code => code.includes('isFromFile')), {sheet: again.getWorksheet('Data'), console: {log: (...args) => said.push(args)}});
    expect(said[0].slice(0, 2)).to.deep.equal(['Chart 1', 'column']);
    // to look at them: CHARTS_FILE=charts.xlsx npx mocha ...
    if (process.env.CHARTS_FILE) fs.writeFileSync(process.env.CHARTS_FILE, buffer);
  });

  it('has a streaming example whose chart has all the values', async () => {
    const [code] = examples.filter(one => one.includes('WorkbookWriter'));
    const output = new PassThrough();
    const chunks = [];
    output.on('data', chunk => chunks.push(chunk));
    const ended = new Promise(resolve => {
      output.on('end', resolve);
    });
    await run(code, {ExcelJS, output});
    await ended;
    const [xml] = await chartsOf(Buffer.concat(chunks));
    expect(xml.match(/<c:ptCount val="1000"\/>/g).length).to.equal(2);
    expect(xml.match(/<c:pt /g).length).to.equal(2002);
  });

  it('has an example in the README', async () => {
    const [code] = examplesOf(read('README.md'), 'Charts\n');
    const workbook = new ExcelJS.Workbook();
    await run(code, {sheet: workbook.addWorksheet('S')});
    expect((await chartsOf(await workbook.xlsx.writeBuffer())).length).to.equal(1);
  });

  it('has all the options, and so have the types', () => {
    const {OPTIONS} = verquire('doc/chart-options');
    const docs = read('docs/exceljs.md');
    const part = docs.slice(docs.indexOf('\n### Chart Options'), docs.indexOf('\n### Modifying Charts'));
    const types = read('index.d.ts');
    const fieldsOf = name => {
      const start = types.indexOf(`export interface ${name} {`);
      return [...types.slice(start, types.indexOf('\n}', start)).matchAll(/^\t(\w+)\??:/gm)].map(([, field]) => field).sort();
    };
    Object.keys(OPTIONS).forEach(name => {
      const own = Object.keys(OPTIONS[name]).sort();
      expect(fieldsOf(name), name).to.deep.equal(own);
      own.forEach(option => expect(part, `${option} of ${name}`).to.match(new RegExp(`\\b${option}\\b`)));
    });
  });
});
