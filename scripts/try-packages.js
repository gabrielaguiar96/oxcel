// Installs the packages of build/npm in an empty project, as a user would, and uses them:
//   node scripts/try-packages.js [npm|bun] [rust|js]
// A small registry serves these packages, and sends all the other requests to npm. The second
// argument is the engine that must be there.
const {spawn} = require('child_process');
const crypto = require('crypto');
const fs = require('fs');
const http = require('http');
const os = require('os');
const path = require('path');

const [client = 'npm', engine = 'rust'] = process.argv.slice(2);
const folder = path.join(__dirname, '../build/npm');

const packages = new Map();
fs.readdirSync(folder, {withFileTypes: true})
  .filter(entry => entry.isDirectory())
  .forEach(({name}) => {
    const json = JSON.parse(fs.readFileSync(path.join(folder, name, 'package.json')));
    packages.set(json.name, {json, tarball: fs.readFileSync(path.join(folder, `${name}-${json.version}.tgz`))});
  });

const TRY = `
const assert = require('assert');
const fs = require('fs');
(async () => {
  const {engine} = require('NAME/lib/engine');
  assert.strictEqual(engine.name, 'ENGINE');
  const ExcelJS = require('NAME');
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Olá');
  for (let i = 1; i <= 5000; i++) sheet.addRow([i, i / 100, 'é 😀 ' + i, new Date(Date.UTC(2026, 0, i % 28 + 1))]);
  sheet.getCell('A1').font = {bold: true};
  await book.xlsx.writeFile('a.xlsx');
  const other = new ExcelJS.Workbook();
  await other.xlsx.readFile('a.xlsx');
  assert.deepStrictEqual(other.getWorksheet('Olá').getSheetValues(), sheet.getSheetValues());
  assert.strictEqual(other.getWorksheet('Olá').getCell('A1').font.bold, true);
  let rows = 0;
  const reader = new ExcelJS.stream.xlsx.WorkbookReader('a.xlsx');
  for await (const one of reader) for await (const row of one) rows += row.getCell(2).value === row.number / 100;
  assert.strictEqual(rows, 5000);
  let isolated = 0;
  for await (const {rows} of ExcelJS.readRows('a.xlsx', {memoryMB: 128})) isolated += rows.length;
  if ((await ExcelJS.listSheets('a.xlsx')).hasMacros !== false) throw new Error('listSheets');
  assert.strictEqual(isolated, 5000);
  if (engine.name === 'rust') {
    // the small program alone: without the file of the child, the reader in JavaScript cannot start
    process.env.OXCEL_CHILD = 'none.js';
    let plain = 0;
    const read = ExcelJS.readRows('a.xlsx', {values: 'plain', warnings: 'cells', memoryMB: 64});
    for await (const {rows} of read) plain += rows.filter(({number, values}) => values[1] === number && values[4] instanceof Date).length;
    assert.strictEqual(plain, 5000);
  }
  const writer = new ExcelJS.stream.xlsx.WorkbookWriter({filename: 'b.xlsx'});
  writer.addWorksheet('x').addRow(['ok']).commit();
  await writer.commit();
  assert(fs.statSync('b.xlsx').size > 1000);
  const {default: imported} = await import('NAME');
  assert.strictEqual(imported.Workbook, ExcelJS.Workbook);
  console.log('ok NAME', engine.name, process.platform, process.arch, process.versions.bun ? 'bun ' + process.versions.bun : 'node ' + process.version);
})().catch(error => { console.error(error); process.exit(1); });
`;

const server = http.createServer((request, response) => {
  const url = decodeURIComponent(request.url.slice(1));
  const [name, tarball] = url.split('/-/');
  const found = packages.get(name);
  if (!found) {
    response.writeHead(302, {location: `https://registry.npmjs.org${request.url}`}).end();
  } else if (tarball) {
    response.end(found.tarball);
  } else {
    const {json} = found;
    const dist = {
      tarball: `http://localhost:${server.address().port}/${name}/-/${name}-${json.version}.tgz`,
      integrity: `sha512-${crypto.createHash('sha512').update(found.tarball).digest('base64')}`,
    };
    const body = {name, 'dist-tags': {latest: json.version, beta: json.version}, versions: {[json.version]: {...json, dist}}};
    response.writeHead(200, {'content-type': 'application/json'}).end(JSON.stringify(body));
  }
});

// Bun takes a beta only if it is asked for
const NAME = '@oxcel/exceljs';
const wanted = packages.get(NAME).json.version.includes('-') ? `${NAME}@beta` : NAME;

server.listen(0, () => {
  const registry = `http://localhost:${server.address().port}/`;
  // in another process, because this one has to answer meanwhile
  const work = `
    const {execFileSync} = require('child_process');
    const run = (file, args) => execFileSync(file, args, {stdio: 'inherit', shell: process.platform === 'win32'});
    const isBun = ${client === 'bun'};
    run('${client}', isBun ? ['add', '${wanted}', 'exceljs@npm:${wanted}'] : ['install', '--no-audit', '--no-fund', '${wanted}', 'exceljs@npm:${wanted}']);
    for (const file of ['name.js', 'alias.js']) run(isBun ? 'bun' : 'node', [file]);
  `;
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-try-'));
  fs.writeFileSync(path.join(dir, 'package.json'), '{"private": true}');
  fs.writeFileSync(path.join(dir, '.npmrc'), `registry=${registry}\ncache=${JSON.stringify(path.join(dir, 'cache'))}\n`);
  Object.entries({name: NAME, alias: 'exceljs'}).forEach(([file, name]) =>
    fs.writeFileSync(path.join(dir, `${file}.js`), TRY.replace(/NAME/g, name).replace('ENGINE', engine))
  );
  const env = {...process.env, BUN_INSTALL_CACHE_DIR: path.join(dir, 'bun-cache')};
  const child = spawn(process.execPath, ['-e', work], {cwd: dir, env, stdio: 'inherit'});
  child.on('close', code => {
    const installed = fs.existsSync(path.join(dir, 'node_modules'))
      ? fs.readdirSync(path.join(dir, 'node_modules')).filter(name => name.startsWith('oxcel'))
      : [];
    console.log(client, 'installed', installed.join(', '));
    process.exit(code);
  });
});
