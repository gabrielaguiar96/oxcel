// Makes the packages for npm in build/npm: @oxcel/exceljs, and one with the binary for each system.
// npm refuses the name `oxcel`, because it looks like that of another package.
//   node scripts/npm.js            all systems, and an error if a binary or dist is missing
//   node scripts/npm.js --some     only the systems whose binary is in native/
// It publishes nothing.
const {execFileSync} = require('child_process');
const fs = require('fs');
const path = require('path');
const main = require('../package.json');

const root = path.join(__dirname, '..');
const out = path.join(root, 'build/npm');

const SYSTEMS = {
  'darwin-arm64': {os: 'darwin', cpu: 'arm64'},
  'darwin-x64': {os: 'darwin', cpu: 'x64'},
  'linux-arm64-gnu': {os: 'linux', cpu: 'arm64', libc: 'glibc'},
  'linux-arm64-musl': {os: 'linux', cpu: 'arm64', libc: 'musl'},
  'linux-x64-gnu': {os: 'linux', cpu: 'x64', libc: 'glibc'},
  'linux-x64-musl': {os: 'linux', cpu: 'x64', libc: 'musl'},
  'win32-x64': {os: 'win32', cpu: 'x64'},
};

const some = process.argv.includes('--some');
const {version, license, author, repository, engines} = main;
const binaryOf = system => path.join(root, `native/oxcel.${system}.node`);
// the program for lib/isolated
const extensionOf = system => (SYSTEMS[system].os === 'win32' ? '.exe' : '');
const programOf = system => path.join(root, `native/oxcel-rows.${system}${extensionOf(system)}`);

const missing = Object.keys(SYSTEMS).filter(system => ![binaryOf(system), programOf(system)].every(fs.existsSync));
if (missing.length && !some) throw new Error(`no binary for ${missing.join(', ')}`);
if (missing.length) console.log(`without ${missing.join(', ')}`);
const systems = Object.keys(SYSTEMS).filter(system => !missing.includes(system));
if (!fs.existsSync(path.join(root, 'dist/exceljs.min.js'))) throw new Error('no dist: npm run build');

const writeJson = (dir, json) => fs.writeFileSync(path.join(dir, 'package.json'), `${JSON.stringify(json, null, 2)}\n`);
const pack = dir => {
  const [{filename, size, unpackedSize}] = JSON.parse(
    execFileSync('npm', ['pack', '--json', '--pack-destination', out, dir], {shell: process.platform === 'win32'})
  );
  console.log(filename, `${(size / 1e6).toFixed(2)} MB, ${(unpackedSize / 1e6).toFixed(2)} MB unpacked`);
};

// what is there from the last time would go into the packages
fs.rmSync(out, {recursive: true, force: true});

systems.forEach(system => {
  const {os, cpu, libc} = SYSTEMS[system];
  const name = `oxcel-${system}`;
  const dir = path.join(out, name);
  fs.mkdirSync(dir, {recursive: true});
  fs.copyFileSync(binaryOf(system), path.join(dir, 'oxcel.node'));
  const program = `oxcel-rows${extensionOf(system)}`;
  fs.copyFileSync(programOf(system), path.join(dir, program));
  // an artifact of GitHub does not keep this
  fs.chmodSync(path.join(dir, program), 0o755);
  fs.copyFileSync(path.join(root, 'LICENSE'), path.join(dir, 'LICENSE'));
  fs.copyFileSync(path.join(root, 'native/THIRD-PARTY-LICENSES.txt'), path.join(dir, 'THIRD-PARTY-LICENSES.txt'));
  fs.writeFileSync(
    path.join(dir, 'README.md'),
    `# ${name}\n\nThe Rust engine of [oxcel](https://www.npmjs.com/package/@oxcel/exceljs) for ${system}. npm installs it with oxcel where it fits.\n`
  );
  writeJson(dir, {
    name,
    version,
    description: `The Rust engine of oxcel for ${system}`,
    license,
    author,
    repository,
    engines,
    main: './oxcel.node',
    files: ['oxcel.node', program, 'THIRD-PARTY-LICENSES.txt'],
    os: [os],
    cpu: [cpu],
    ...(libc && {libc: [libc]}),
  });
  pack(dir);
});

const dir = path.join(out, 'oxcel-exceljs');
fs.mkdirSync(dir, {recursive: true});
main.files.forEach(file => {
  const from = path.join(root, file);
  // the source maps are most of dist
  const filter = name => !name.endsWith('.map');
  fs.cpSync(from, path.join(dir, file), {recursive: true, filter});
});
const withoutMaps = folder =>
  fs.readdirSync(folder, {withFileTypes: true}).forEach(entry => {
    const file = path.join(folder, entry.name);
    if (entry.isDirectory()) withoutMaps(file);
    else if (file.endsWith('.js')) {
      const text = fs.readFileSync(file, 'utf8');
      const clean = text.replace(/\n\/\/# sourceMappingURL=\S+\s*$/, '\n');
      if (clean !== text) fs.writeFileSync(file, clean);
    }
  });
withoutMaps(path.join(dir, 'dist'));

const {private: _, scripts, devDependencies, ...published} = main;
// Exactly this version: the two sides of the engine have to fit
published.optionalDependencies = Object.fromEntries(Object.keys(SYSTEMS).map(system => [`oxcel-${system}`, version]));
writeJson(dir, published);
pack(dir);
