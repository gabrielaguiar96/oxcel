const path = require('path');
const {serverMemory} = require('../engine/limits');

const MB = 1024 * 1024;

const DEFAULTS = {
  // more than what an empty process needs, that is 40 to 70 MB
  memoryMB: Math.max(64, Math.min(512, Math.floor(serverMemory() / 4 / MB))),
  timeoutMs: 30000,
  maxProcesses: 2,
};

const LIMITS = ['maxSheets', 'maxRows', 'maxCols', 'maxCells'];

const OPTIONS = [
  ...Object.keys(DEFAULTS),
  ...LIMITS,
  'maxResultMB',
  'signal',
  'values',
  'format',
  'csv',
  'sheets',
  'allowIncomplete',
  'password',
  'repeatMerged',
  'warnings',
];
// a list of the sheets has no rows
const LIST_OPTIONS = [...Object.keys(DEFAULTS), 'maxSheets', 'signal', 'format', 'csv', 'allowIncomplete', 'password'];

const positive = (options, name) => {
  const {[name]: value = DEFAULTS[name]} = options;
  if (value === undefined && LIMITS.includes(name)) return undefined;
  if (typeof value !== 'number' || !(value > 0)) throw new TypeError(`${name} must be a number above 0`);
  return value;
};

const toBuffer = source => {
  if (Buffer.isBuffer(source)) return source;
  if (ArrayBuffer.isView(source)) return Buffer.from(source.buffer, source.byteOffset, source.byteLength);
  if (source instanceof ArrayBuffer) return Buffer.from(source);
  throw new TypeError('The file must be a path, a Buffer, a Uint8Array or an ArrayBuffer');
};

const isSheet = sheet => typeof sheet === 'string' || (Number.isInteger(sheet) && sheet > 0);

// the request for the child
const requestOf = (source, options, isList) => {
  // a limit with a wrong name would be no limit
  const known = isList ? LIST_OPTIONS : OPTIONS;
  for (const name of Object.keys(options)) {
    if (!known.includes(name)) throw new TypeError(`${isList ? 'listSheets' : 'readRows'} has no option ${name}`);
  }
  const {format, csv, sheets, values, allowIncomplete, password, maxResultMB = positive(options, 'memoryMB')} = options;
  const {repeatMerged = true, warnings} = options;
  if (csv !== undefined) require('./csv').checkOptions(csv);
  if (![undefined, true, false].includes(allowIncomplete)) throw new TypeError('allowIncomplete must be true or false');
  if (password !== undefined && typeof password !== 'string') throw new TypeError('password must be a text');
  if (typeof repeatMerged !== 'boolean') throw new TypeError('repeatMerged must be true or false');
  if (![undefined, 'cells'].includes(warnings)) throw new TypeError('warnings must be "cells", or not there');
  if (![undefined, 'plain'].includes(values)) throw new TypeError('values must be "plain", or not there');
  if (![undefined, 'excel', 'csv'].includes(format)) throw new TypeError('format must be "excel" or "csv"');
  if (sheets !== undefined && !(Array.isArray(sheets) && sheets.length && sheets.every(isSheet))) {
    throw new TypeError('sheets must be a list of names, or of places from 1');
  }
  const isPath = typeof source === 'string';
  const bytes = isPath ? undefined : toBuffer(source);
  // Only the name or the caller says that a file is a CSV. Every broken file would be one too
  const isCsv = format ? format === 'csv' : isPath && /\.csv$/i.test(source);
  const limits = {};
  for (const name of LIMITS) limits[name] = positive(options, name);
  const request = {
    isCsv,
    isList,
    sheets,
    maxResult: positive({maxResultMB}, 'maxResultMB') * MB,
    isPlain: values === 'plain',
    repeatsMerged: repeatMerged,
    onlyOfCells: warnings === 'cells',
    allowIncomplete,
    password,
    limits,
    csv: isCsv ? {...csv} : undefined,
    path: isPath ? path.resolve(source) : undefined,
    length: isPath ? undefined : bytes.length,
  };
  return {
    request,
    bytes,
    signal: options.signal,
    memory: positive(options, 'memoryMB') * MB,
    timeoutMs: positive(options, 'timeoutMs'),
    maxProcesses: positive(options, 'maxProcesses'),
  };
};

module.exports = {MB, DEFAULTS, toBuffer, requestOf};
