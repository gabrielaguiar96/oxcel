// The program of native/src/rows, that reads the rows of most files in a small part of the time and the memory of a
// child in JavaScript. What it does not know it refuses before the first row, and then that child reads the file.
//  OXCEL_READER=path  where it is, if it is not next to the binary of the Rust engine
//  OXCEL_READER=js    do not use it
const fs = require('fs');
const path = require('path');
const platform = require('../engine/platform');
const {maxTotal} = require('../engine/limits');

// native/src/rows/main.rs has these too
const VERSION = 2;
const REPEATS = 1;
const ALL_WARNINGS = 2;

const LIMITS = ['maxSheets', 'maxRows', 'maxCols', 'maxCells'];
const EXTENSION = process.platform === 'win32' ? '.exe' : '';
const NAME = `oxcel-rows${EXTENSION}`;

const isFile = file => {
  try {
    return fs.statSync(file).isFile();
  } catch (error) {
    return false;
  }
};

// The one of the repository, or that of the package that npm installs for this system
let installed;
const findInstalled = () => {
  if (installed !== undefined) return installed;
  installed = null;
  try {
    const system = platform();
    const built = path.join(__dirname, `../../native/oxcel-rows.${system}${EXTENSION}`);
    const file = isFile(built) ? built : path.join(path.dirname(require('module').createRequire(__filename).resolve(`oxcel-${system}`)), NAME);
    if (isFile(file)) installed = file;
  } catch (error) {
    // no binary for this system
  }
  return installed;
};

// Undefined if there is none, or if the user wants another engine
const findReader = () => {
  const {OXCEL_READER: own, OXCEL_BINARY: binary, OXCEL_ENGINE: engine} = process.env;
  if (own === 'js' || (engine && engine !== 'rust')) return undefined;
  if (own) return path.resolve(own);
  if (!binary) return findInstalled() || undefined;
  const file = path.join(path.dirname(path.resolve(binary)), NAME);
  return isFile(file) ? file : undefined;
};

const numbers = (...values) => {
  const bytes = Buffer.alloc(values.length * 8);
  values.forEach((value, i) => bytes.writeDoubleLE(value, i * 8));
  return bytes;
};
const text = value => {
  const bytes = Buffer.from(value);
  return [numbers(bytes.length), bytes];
};

// what it can do, if it knows the file
const isFor = ({isCsv, isList, isPlain, password, allowIncomplete}) =>
  isPlain && !isCsv && !isList && password === undefined && !allowIncomplete;

// All of a request but the file. `most` is how many bytes more than it has may come out of a zip
const encodeHead = ({repeatsMerged, onlyOfCells, maxResult, limits, sheets = []}, most) => {
  const flags = (repeatsMerged ? REPEATS : 0) + (onlyOfCells ? 0 : ALL_WARNINGS);
  return Buffer.concat([
    Buffer.from([0, 0, 0, 0, VERSION, flags]),
    numbers(maxResult, most, ...LIMITS.map(name => (limits[name] === undefined ? Infinity : limits[name]))),
    numbers(sheets.length),
    ...[].concat(...sheets.map(sheet => (typeof sheet === 'number' ? [Buffer.from([0]), numbers(sheet)] : [Buffer.from([1]), ...text(sheet)]))),
  ]);
};

// The request: that, and the path of the file or how many bytes come after it. The first 4 bytes are the length of the
// others
const encodeRequest = (head, file, length) => {
  const name = file === undefined ? undefined : Buffer.from(file);
  const at = head.length;
  const bytes = Buffer.allocUnsafe(at + 9 + (name ? name.length : 0));
  bytes.set(head, 0);
  bytes.writeUInt32LE(bytes.length - 4, 0);
  bytes[at] = name ? 0 : 1;
  bytes.writeDoubleLE(name ? name.length : length, at + 1);
  if (name) bytes.set(name, at + 9);
  return bytes;
};

// Only these of the environment go to a process. The others may have passwords, or change how the process starts
const KEPT = ['LANG', 'LC_ALL', 'LD_LIBRARY_PATH', 'SYSTEMROOT', 'WINDIR'];

const keep = names => {
  const env = {};
  for (const name of names) if (process.env[name] !== undefined) env[name] = process.env[name];
  return env;
};

const maxUnpacked = memory => Math.min(maxTotal(), memory);

const argsOf = (file, memory) => [file, String(Math.floor(memory)), String(process.pid)];

// `Bun.spawn` needs 5 MB less in the server than the streams of Node that Bun has. Before this version it takes all
// that a process writes, whether somebody reads it or not. Nobody tried it on Windows
const canSpawn = (() => {
  const {bun} = process.versions;
  if (!bun || process.platform === 'win32') return false;
  const [major, minor] = bun.split('.').map(Number);
  return major > 1 || (major === 1 && minor >= 4);
})();

// It is an error if it does not start. `input` is all of its standard input, or 'pipe'
const spawnInBun = (file, memory, env, input) =>
  globalThis.Bun.spawn(argsOf(file, memory), {cwd: path.dirname(file), env, stdin: input, stdout: 'pipe', stderr: 'pipe'});

module.exports = {KEPT, keep, maxUnpacked, findReader, isFor, encodeHead, encodeRequest, argsOf, canSpawn, spawnInBun};
