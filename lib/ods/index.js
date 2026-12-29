// The .ods of LibreOffice, OpenOffice and Google Sheets. What `load` gives is a workbook like that of an .xlsx, so it
// can be saved as one. ./write.js makes an .ods
const {checkSizes, filledCounter} = require('../engine/limits');
const toBytes = require('../utils/to-bytes');
const lazy = require('../utils/lazy')({
  ZipReader: () => require('../utils/zip-reader'),
  CutZip: () => require('../utils/cut-zip'),
  Xml: () => require('./xml'),
  Reader: () => require('./read'),
});

const MIME = /^application\/(?:vnd\.oasis\.opendocument|x-vnd\.oasis\.opendocument)\.([a-z-]+)/;
const NAME = 'mimetype';

// The first file of the zip is not compressed, and says what the zip is. Undefined for another file
const kindOf = data => {
  const bytes =
    data instanceof ArrayBuffer ? Buffer.from(data, 0, Math.min(200, data.byteLength)) : data;
  if (!bytes || !(bytes.length > 60) || bytes[0] !== 0x50 || bytes[1] !== 0x4b || bytes[2] !== 3)
    return undefined;
  // a Uint8Array too
  const head = Buffer.from(bytes.slice(0, 200)).toString('latin1');
  const length = bytes[26] + (bytes[27] * 256);
  if (head.slice(30, 30 + length) !== NAME) return undefined;
  const extra = bytes[28] + (bytes[29] * 256);
  const [, kind] = MIME.exec(head.slice(30 + length + extra)) || [];
  return kind;
};
const isOds = data => kindOf(data) !== undefined;

const OTHERS = {
  text: 'a text document (.odt)',
  presentation: 'a presentation (.odp)',
  graphics: 'a drawing (.odg)',
  database: 'a database (.odb)',
};

const passwordError = () =>
  Object.assign(
    new Error(
      'The .ods file has a password, and oxcel does not open those. Save it without one and try again'
    ),
    {
      code: 'OXCEL_PASSWORD',
    }
  );

// {names, get, bytes}
const open = async data => {
  // the first file of some is another one
  const kind = kindOf(data) || 'spreadsheet';
  if (!kind.startsWith('spreadsheet')) {
    throw new Error(
      `This is ${
        OTHERS[kind.replace(/-template$/, '')] || `an OpenDocument file (${kind})`
      } and not a spreadsheet`
    );
  }
  lazy.CutZip.checkEnd(data);
  const {files} = await lazy.ZipReader.load(data);
  const names = Object.keys(files).filter(name => !files[name].dir);
  const length = data.length || data.byteLength || 0;
  let unpacked = 0;
  const get = async name => {
    if (!files[name] || files[name].dir) return undefined;
    // the size that the zip says comes before the work
    unpacked += Math.max(0, files[name]._data.uncompressedSize || 0);
    checkSizes([unpacked], length, []);
    return files[name].async('nodebuffer');
  };
  const type = files[NAME] ? `${await get(NAME)}` : '';
  if (type.includes('sun.xml'))
    throw new Error(
      'This is an old .sxc file of OpenOffice 1. Save it as .xlsx or .ods and try again'
    );
  if (files['encrypted-package']) throw passwordError();
  const manifest = await get('META-INF/manifest.xml');
  // the content cannot be read then
  if (manifest && manifest.includes('encryption-data')) throw passwordError();
  if (!files['content.xml']) throw new Error('The .ods file is damaged: it has no content.xml');
  return {names, get};
};

const damaged = (part, error) =>
  Object.assign(new Error(`The part ${part} of the file cannot be read: ${error.message}`), {
    part,
    cause: error,
  });

const treeOf = async (file, name) => {
  const bytes = await file.get(name);
  if (!bytes) return undefined;
  try {
    return lazy.Xml.treeOf(bytes);
  } catch (error) {
    throw damaged(name, error);
  }
};

// Looks at the limits of the user for the cells of one sheet. `filled` is of lib/isolated
const counterOf = ({maxRows, maxCols, filled}) => {
  const count = filled && filledCounter(filled);
  let rows = 0;
  let last;
  return (row, col) => {
    if (row !== last) rows++;
    last = row;
    if (maxRows && rows > maxRows) throw new Error(`Max row count (${maxRows}) exceeded`);
    if (maxCols && col > maxCols) throw new Error(`Max column count (${maxCols}) exceeded`);
    if (count) count(row, col);
  };
};

const load = async (workbook, data, options) => {
  const bytes = toBytes(data) || data;
  const file = await open(bytes);
  const parts = {};
  for (const name of ['styles', 'settings', 'meta']) {
    // eslint-disable-next-line no-await-in-loop
    parts[name] = await treeOf(file, `${name}.xml`);
  }
  return lazy.Reader.read(workbook, {file, parts, options: options || {}, counterOf, damaged});
};

// {sheets: [{id, name, state}], hasMacros}, without the cells
const sheetsOf = async data => {
  const file = await open(toBytes(data) || data);
  const content = await file.get('content.xml');
  try {
    return {
      sheets: lazy.Reader.sheetsOf(content),
      hasMacros: file.names.some(name => /^(?:Basic|Scripts)\//.test(name)),
    };
  } catch (error) {
    throw error.code ? error : damaged('content.xml', error);
  }
};

module.exports = {isOds, load, sheetsOf};
