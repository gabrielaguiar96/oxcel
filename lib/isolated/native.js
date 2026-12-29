// The program of native/src/rows, that reads the rows of most files in a small part of the time and the memory of a
// child in JavaScript. What it does not know it refuses before the first row, and then that child reads the file.
//  OXCEL_READER=path  where it is, if it is not next to the binary of the Rust engine
//  OXCEL_READER=js    do not use it
const {spawn} = require('child_process');
const fs = require('fs');
const {createRequire} = require('module');
const path = require('path');
const platform = require('../engine/platform');
const {NodeProcess, BunProcess, canSpawn} = require('./process');

// native/src/rows/main.rs has these too
const VERSION = 1;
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
    const file = isFile(built) ? built : path.join(path.dirname(createRequire(__filename).resolve(`oxcel-${system}`)), NAME);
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

// what it can do, if it knows the file
const isFor = ({isCsv, isList, isPlain, password, allowIncomplete}) =>
  isPlain && !isCsv && !isList && password === undefined && !allowIncomplete;

const numbers = (...values) => {
  const bytes = Buffer.alloc(values.length * 8);
  values.forEach((value, i) => bytes.writeDoubleLE(value, i * 8));
  return bytes;
};
const text = value => {
  const bytes = Buffer.from(value);
  return [numbers(bytes.length), bytes];
};

// `maxTotal` is how many bytes more than it has may come out of a zip
const encodeRequest = ({path: file, length, repeatsMerged, onlyOfCells, maxResult, limits, sheets = []}, maxTotal) => {
  const flags = (repeatsMerged ? REPEATS : 0) + (onlyOfCells ? 0 : ALL_WARNINGS);
  const body = Buffer.concat([
    Buffer.from([VERSION, flags]),
    numbers(maxResult, maxTotal, ...LIMITS.map(name => (limits[name] === undefined ? Infinity : limits[name]))),
    numbers(sheets.length),
    ...[].concat(...sheets.map(sheet => (typeof sheet === 'number' ? [Buffer.from([0]), numbers(sheet)] : [Buffer.from([1]), ...text(sheet)]))),
    ...(file === undefined ? [Buffer.from([1]), numbers(length)] : [Buffer.from([0]), ...text(file)]),
  ]);
  const head = Buffer.alloc(4);
  head.writeUInt32LE(body.length, 0);
  return Buffer.concat([head, body]);
};

const start = (file, memory, env) => {
  const args = [String(Math.floor(memory)), String(process.pid)];
  const options = {cwd: path.dirname(file), env, windowsHide: true};
  if (canSpawn()) return new BunProcess(file, args, options);
  return new NodeProcess(spawn(file, args, {...options, stdio: ['pipe', 'pipe', 'pipe']}), 1);
};

module.exports = {findReader, isFor, encodeRequest, start};
