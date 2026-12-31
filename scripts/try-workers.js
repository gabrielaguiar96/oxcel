// Uses the file for the browser in `workerd`, the program that runs Cloudflare Workers:
//   npm install --no-save workerd
//   npm run build && node scripts/try-workers.js
/* global fetch */
const assert = require('assert');
const {spawn} = require('child_process');
const fs = require('fs');
const net = require('net');
const os = require('os');
const path = require('path');

const ExcelJS = require('..');

const WORKER = `
import ExcelJS from 'oxcel';
export default {
  async fetch(request) {
    try {
      const sent = new ExcelJS.Workbook();
      await sent.xlsx.load(await request.arrayBuffer());
      const sheet = sent.getWorksheet('Página');
      sheet.addRow(['new', new Date(Date.UTC(2026, 0, 2)), {formula: 'SUM(C1:C2000)', result: 5}]);
      await sheet.protect('secret', {spinCount: 1000});
      const open = await sent.xlsx.writeBuffer();
      const again = new ExcelJS.Workbook();
      await again.xlsx.load(open);
      const csv = await again.csv.writeBuffer();
      return new Response(await again.xlsx.writeBuffer({password: 'pássword'}), {headers: {csv: String(csv.length)}});
    } catch (error) {
      return new Response(error.stack, {status: 500});
    }
  },
};
`;

const CONFIG = (port, date) => `
using Workerd = import "/workerd/workerd.capnp";
const config :Workerd.Config = (
  services = [(name = "main", worker = .main)],
  sockets = [(name = "http", address = "127.0.0.1:${port}", http = (), service = "main")]
);
const main :Workerd.Worker = (
  modules = [(name = "worker", esModule = embed "worker.js"), (name = "oxcel", commonJsModule = embed "oxcel.js")],
  compatibilityDate = "${date}"
);
`;

const freePort = () =>
  new Promise((resolve, reject) => {
    const server = net.createServer();
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => {
      const {port} = server.address();
      server.close(() => resolve(port));
    });
  });

// `fetch` fails while the program starts
async function send(port, body, tries = 50) {
  try {
    return await fetch(`http://127.0.0.1:${port}/`, {method: 'POST', body});
  } catch (error) {
    if (!tries) throw error;
    await new Promise(resolve => {
      setTimeout(resolve, 200);
    });
    return send(port, body, tries - 1);
  }
}

(async () => {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'oxcel-workers-'));
  const port = await freePort();
  fs.writeFileSync(path.join(folder, 'worker.js'), WORKER);
  fs.writeFileSync(path.join(folder, 'config.capnp'), CONFIG(port, '2026-01-01'));
  fs.copyFileSync(path.join(__dirname, '../dist/exceljs.min.js'), path.join(folder, 'oxcel.js'));
  // the package gives the path of the program
  // eslint-disable-next-line import/no-unresolved, node/no-missing-require, node/no-extraneous-require
  const program = require('workerd').default;
  const child = spawn(program, ['serve', path.join(folder, 'config.capnp')], {stdio: 'inherit'});
  try {
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet('Página');
    for (let i = 1; i <= 2000; i++) sheet.addRow([`name ${i}`, new Date(Date.UTC(2026, 0, 1)), i / 4]);
    sheet.getCell('A1').font = {bold: true};

    const response = await send(port, await book.xlsx.writeBuffer());
    const body = Buffer.from(await response.arrayBuffer());
    assert.strictEqual(response.status, 200, body.toString());
    assert(Number(response.headers.get('csv')) > 50000);

    const back = new ExcelJS.Workbook();
    await back.xlsx.load(body, {password: 'pássword'});
    const result = back.getWorksheet('Página');
    assert.strictEqual(result.rowCount, 2001);
    assert.deepStrictEqual(result.getRow(1000).values.slice(1), ['name 1000', new Date(Date.UTC(2026, 0, 1)), 250]);
    assert.strictEqual(result.getCell('C2001').formula, 'SUM(C1:C2000)');
    assert.strictEqual(result.getCell('A1').font.bold, true);
    assert(result.sheetProtection);
    console.log('it works in workerd');
  } finally {
    child.kill();
    fs.rmSync(folder, {recursive: true, force: true});
  }
})().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
