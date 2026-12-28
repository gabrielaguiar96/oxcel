/* eslint-disable node/no-unsupported-features/es-builtins, node/no-unsupported-features/node-builtins */
/* global window, fetch, btoa, performance */
// Compares the libraries in browsers, with the same work as run.js:
//   npm install && npm run build && npm install --prefix bench
//   npx --prefix bench playwright-core install --with-deps chromium firefox webkit
//   node bench/browser.js [rounds] [laps] [browsers] [libraries] > browser.json
// Each round opens a new browser for each measure, one at a time, and changes who goes first.
const assert = require('assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const esbuild = require('esbuild');
const playwright = require('playwright-core');
const cases = require('./cases');
const look = require('./look');

const [rounds = 5, laps = 6, browsers = 'chromium,firefox,webkit', libraries = 'exceljs,oxcel,hucre,documonster'] =
  process.argv.slice(2);
const libs = libraries.split(',');
const median = list => list.sort((a, b) => a - b)[list.length >> 1];
const folderOf = lib => path.join(__dirname, lib === 'oxcel' ? '..' : `node_modules/${lib}`);
const versionOf = lib => JSON.parse(fs.readFileSync(path.join(folderOf(lib), 'package.json'))).version;

// cases.js and others.js as they are, in one file for a page. Only their use of the disk stays out
const noDisk = {
  name: 'no-disk',
  setup(build) {
    build.onResolve({filter: /^(fs|os|path)$/}, ({path: name}) => ({path: name, namespace: 'no-disk'}));
    build.onLoad({filter: /.*/, namespace: 'no-disk'}, () => ({contents: 'module.exports = {join: () => "", tmpdir: () => ""}'}));
  },
};
const bundle = async contents => {
  const {outputFiles} = await esbuild.build({
    stdin: {contents, resolveDir: __dirname},
    bundle: true,
    minify: true,
    write: false,
    platform: 'browser',
    define: {'process.env.SIZE': 'undefined', 'process.env.NODE_ENV': '"production"'},
    plugins: [noDisk],
  });
  return outputFiles[0].text;
};
const scriptsOf = async lib => {
  const work = await bundle('window.cases = require("./cases")');
  if (lib === 'exceljs' || lib === 'oxcel') return [work, fs.readFileSync(path.join(folderOf(lib), 'dist/exceljs.min.js'), 'utf8')];
  return [work, await bundle(`window.other = require("./others").${lib}`)];
};

// This one runs in the page
const measure = async ({name, laps: times, input, wantsFile}) => {
  const {ExcelJS, other} = window;
  const library = other ? await other.load() : ExcelJS;
  const run = other ? other[name] : window.cases[name].run;
  const toBytes = async text => new Uint8Array(await (await fetch(`data:;base64,${text}`)).arrayBuffer());
  const data = name === 'read' ? await toBytes(input) : window.cases[name].prepare();
  const taken = [];
  let result;
  for (let k = 0; k <= times; k++) {
    result = null;
    // what the lap before left for later does not count in this one
    await new Promise(resolve => setTimeout(resolve, 50));
    const start = performance.now();
    result = await run(library, data);
    taken.push(performance.now() - start);
  }
  if (name === 'read') return {taken};
  const bytes = new Uint8Array(result);
  let text = '';
  for (let i = 0; wantsFile && i < bytes.length; i += 8192) text += String.fromCharCode(...bytes.subarray(i, i + 8192));
  return {taken, bytes: bytes.length, file: btoa(text)};
};

(async () => {
  await cases.read.before(require('exceljs'));
  const input = cases.read.prepare().toString('base64');
  const scripts = Object.fromEntries(await Promise.all(libs.map(async lib => [lib, await scriptsOf(lib)])));
  const results = [];
  for (const browser of browsers.split(',')) {
    let version;
    const open = async (lib, name, wantsFile) => {
      const app = await playwright[browser].launch();
      version = app.version();
      try {
        const page = await app.newPage();
        for (const content of scripts[lib]) await page.addScriptTag({content});
        return await page.evaluate(measure, {name, laps: +laps, input: name === 'read' ? input : '', wantsFile});
      } finally {
        await app.close();
      }
    };
    for (const name of Object.keys(cases)) {
      const runs = Object.fromEntries(libs.map(lib => [lib, []]));
      let expected;
      for (let k = 0; k < rounds; k++) {
        const first = k % libs.length;
        for (const lib of [...libs.slice(first), ...libs.slice(0, first)]) {
          const run = await open(lib, name, !k);
          runs[lib].push(run);
          if (!k && name !== 'read') {
            const actual = await look(Buffer.from(run.file, 'base64'));
            // each library has its own default format for a date without one
            if (name === 'generate') actual.date = /y/.test(actual.date);
            expected = expected || actual;
            assert.deepStrictEqual(actual, expected, `${lib} ${name}`);
          }
        }
      }
      const of = lib => {
        const warm = runs[lib].map(run => median(run.taken.slice(1)));
        return {
          first: Math.round(median(runs[lib].map(run => run.taken[0]))),
          warm: Math.round(median(warm)),
          range: [Math.min(...warm), Math.max(...warm)].map(Math.round),
          bytes: runs[lib][0].bytes,
        };
      };
      const row = {browser, version, case: name, ...Object.fromEntries(libs.map(lib => [lib, of(lib)]))};
      results.push(row);
      libs.forEach(lib => console.error(browser, name.padEnd(8), lib.padEnd(11), JSON.stringify(row[lib])));
    }
  }
  const system = `${process.platform} ${process.arch}, ${os.cpus()[0].model.trim()}`;
  const versions = Object.fromEntries(libs.map(lib => [lib, versionOf(lib)]));
  const date = new Date().toISOString().slice(0, 10);
  console.log(JSON.stringify({date, system, rounds: +rounds, laps: +laps, versions, results}, null, 2));
})().catch(error => {
  console.error(error);
  process.exit(1);
});
