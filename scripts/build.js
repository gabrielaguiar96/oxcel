// Makes dist/: the files for the browser, and lib/ for old programs (es5).
//   npm run build
const babel = require('@babel/core');
const esbuild = require('esbuild');
const fs = require('fs');
const path = require('path');
const terser = require('terser');

const root = path.join(__dirname, '..');
const dist = path.join(root, 'dist');
const inRoot = name => path.join(root, name);

const BROWSERS = {chrome: '66', edge: '79', firefox: '60', safari: '12'};

// Babel makes the code for these browsers, and esbuild puts it in one file. If esbuild does both, Chrome is some
// percent slower
const known = new Map();
const forOldBrowsers = file => {
  if (!known.has(file)) {
    const presets = [['@babel/preset-env', {targets: BROWSERS, modules: false}]];
    const how = {presets, babelrc: false, configFile: false, compact: false, sourceMaps: 'inline', sourceType: 'unambiguous', cwd: root};
    known.set(file, babel.transformFileAsync(file, how).then(({code}) => code));
  }
  return known.get(file);
};

// what only a server does. For an .xls, lib/xls/index.js says that a browser cannot read it
const isOfServer = name =>
  (/^lib\/xls\/[^/]+$/.test(name) && !/^lib\/xls\/(index|xml)\.js$/.test(name)) ||
  name === 'lib/engine/native.js' ||
  name === 'lib/xlsx/incomplete.js';
// what only dist/exceljs.formats.min.js has. In the others, lib/utils/other-format.js says it
const isOfFormats = name => /^lib\/(xlsb|ods)\/[^/]+$/.test(name);

// the modules of Node
const BUILTINS = {
  buffer: 'scripts/browser-buffer.js',
  crypto: 'scripts/browser-crypto.js',
  os: 'scripts/browser-os.js',
  stream: 'scripts/browser-stream.js',
  util: 'scripts/browser-util.js',
  zlib: 'scripts/browser-zlib.js',
};
// the packages that have the name of one
const PACKAGES = ['events', 'string_decoder'];
// those that a browser never asks for anything. Another one is an error here
const NONE = ['fs', 'module'];

const forBrowser = isLeftOut => ({
  name: 'for-browser',
  setup(build) {
    const empty = {path: 'empty', namespace: 'empty'};
    build.onLoad({filter: /.*/, namespace: 'empty'}, () => ({contents: 'module.exports = {};'}));
    build.onLoad({filter: /\.js$/}, async ({path: file}) => ({contents: await forOldBrowsers(file)}));
    build.onResolve({filter: /.*/}, async ({path: name, pluginData, ...how}) => {
      if (pluginData === forBrowser) return undefined;
      if (BUILTINS[name]) return {path: inRoot(BUILTINS[name])};
      if (PACKAGES.includes(name)) return {path: require.resolve(`${name}/`)};
      if (NONE.includes(name)) return empty;
      const {importer, resolveDir, kind} = how;
      const found = await build.resolve(name, {importer, resolveDir, kind, pluginData: forBrowser});
      const own = found.path && path.relative(root, found.path).split(path.sep).join('/');
      return own && isLeftOut(own) ? empty : found;
    });
  },
});

// The files work as a <script>, with require, and with AMD
const HEAD = `(function(make) {
  if (typeof exports === "object" && typeof module !== "undefined") module.exports = make();
  else if (typeof define === "function" && define.amd) define([], make);
  else (typeof window !== "undefined" ? window : typeof global !== "undefined" ? global : typeof self !== "undefined" ? self : this).ExcelJS = make();
})(function() {
var global = typeof globalThis !== "undefined" ? globalThis : typeof self !== "undefined" ? self : typeof window !== "undefined" ? window : {};
var module = {exports: {}}, exports = module.exports;`;
const TAIL = `return module.exports;
});`;

const today = new Date().toISOString().slice(0, 10).split('-').reverse().join('-');

// {code, map}: all that the file `from` of lib/ needs
const bundle = async (from, isLeftOut) => {
  const {outputFiles, warnings} = await esbuild.build({
    entryPoints: [inRoot(from)],
    outfile: path.join(dist, 'exceljs.js'),
    write: false,
    bundle: true,
    format: 'cjs',
    platform: 'browser',
    mainFields: ['main'],
    target: Object.keys(BROWSERS).map(name => name + BROWSERS[name]),
    charset: 'ascii',
    sourcemap: 'external',
    inject: [inRoot('scripts/browser-globals.js')],
    plugins: [forBrowser(isLeftOut)],
    banner: {js: HEAD},
    footer: {js: TAIL},
    logLevel: 'warning',
  });
  if (warnings.length) throw new Error(`${from}: esbuild has ${warnings.length} warnings`);
  const [map, code] = ['.map', '.js'].map(end => outputFiles.find(({path: name}) => name.endsWith(end)).text);
  return {code, map};
};

// smaller than what esbuild makes, after gzip too
const minified = ({code, map}, name) =>
  terser.minify(code, {
    ecma: 2017,
    format: {ascii_only: true, preamble: `/*! ExcelJS ${today} */`},
    sourceMap: map && {content: map, filename: name},
  });

const write = (name, {code, map}) => {
  fs.writeFileSync(path.join(dist, name), map ? `${code}\n//# sourceMappingURL=${name}.map\n` : code);
  if (map) fs.writeFileSync(path.join(dist, `${name}.map`), map);
};

const filesIn = folder =>
  fs.readdirSync(inRoot(folder), {withFileTypes: true}).flatMap(entry => {
    const name = `${folder}/${entry.name}`;
    return entry.isDirectory() ? filesIn(name) : name;
  });

const toEs5 = async name => {
  const to = path.join(dist, 'es5', path.relative('lib', name));
  fs.mkdirSync(path.dirname(to), {recursive: true});
  const map = `${path.basename(name)}.map`;
  const made = await babel.transformFileAsync(inRoot(name), {
    presets: ['@babel/preset-env'],
    babelrc: false,
    configFile: false,
    compact: false,
    sourceMaps: true,
    cwd: root,
  });
  fs.writeFileSync(to, `${made.code}\n//# sourceMappingURL=${map}`);
  fs.writeFileSync(`${to}.map`, JSON.stringify(made.map));
};

(async () => {
  fs.rmSync(dist, {recursive: true, force: true});
  fs.mkdirSync(dist);
  const isExtra = name => isOfServer(name) || isOfFormats(name);
  const both = async (from, name) => {
    const made = await bundle(from, isExtra);
    write(`${name}.js`, made);
    write(`${name}.min.js`, await minified(made, `${name}.min.js`));
  };
  const formats = async () => {
    const {code} = await bundle('lib/exceljs.browser.js', isOfServer);
    write('exceljs.formats.min.js', await minified({code}));
  };
  await Promise.all([
    both('lib/exceljs.browser.js', 'exceljs'),
    both('lib/exceljs.bare.js', 'exceljs.bare'),
    formats(),
  ]);
  for (const name of filesIn('lib')) if (name.endsWith('.js')) await toEs5(name);
  fs.copyFileSync(path.join(dist, 'es5/exceljs.nodejs.js'), path.join(dist, 'es5/index.js'));
  fs.copyFileSync(inRoot('LICENSE'), path.join(dist, 'LICENSE'));
  fs.copyFileSync(inRoot('scripts/formats.d.ts'), path.join(dist, 'exceljs.formats.min.d.ts'));
})().catch(error => {
  console.error(error);
  process.exit(1);
});
