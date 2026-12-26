// Tools to compare with the original ExcelJS.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');

const DATA = path.join(__dirname, '../integration/data');

// {name: content} of the files in a zip, in order. Folders do not count.
exports.parts = async buffer => {
  const zip = await JSZip.loadAsync(buffer, {checkCRC32: true});
  const parts = {};
  for (const file of Object.values(zip.files)) {
    if (!file.dir) parts[file.name] = await file.async('nodebuffer');
  }
  return parts;
};

// The format fixes the order of the elements of a sheet
exports.ORDER =
  'sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetProtection autoFilter mergeCells conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks drawing legacyDrawing picture tableParts extLst'.split(
    ' '
  );

// ExcelJS breaks it at times, and Excel may refuse the file. This puts right what follows the rows
const END = '</sheetData>';
const inOrder = xml => {
  const at = xml.lastIndexOf(END);
  if (at < 0) return xml;
  const place = element => exports.ORDER.indexOf(/\w+/.exec(element)[0]);
  const rest = xml
    .slice(at + END.length)
    .replace(/(?:<(\w+)(?: [^>]*?)?(?:\/>|>[^]*?<\/\1>))+/, all =>
      all
        .match(/<(\w+)(?: [^>]*?)?(?:\/>|>[^]*?<\/\1>)/g)
        .sort((x, y) => place(x) - place(y))
        .join('')
    );
  return xml.slice(0, at + END.length) + rest;
};

// ExcelJS drops names that are not a list of ranges, and the sheet of the others. The rest is the same
const NAMES = /<definedNames>(.*)<\/definedNames>/s;
const withNamesOf = (xml, mine) => {
  const name = text => /name="[^"]*"/.exec(text)[0];
  const all = text => ((NAMES.exec(text) || [])[1] || '').split(/(?<=<\/definedName>)/).filter(Boolean);
  const left = all(mine).map(name);
  all(xml).forEach(text => expect(left).to.include(name(text)));
  const [names = ''] = NAMES.exec(mine) || [];
  return xml.replace(NAMES, '').replace('</sheets>', () => `</sheets>${names}`);
};

exports.expectSameParts = (actual, expected) => {
  expect(Object.keys(actual)).to.deep.equal(Object.keys(expected));
  Object.keys(expected).forEach(name => {
    if (actual[name].equals(expected[name])) return;
    const a = actual[name].toString();
    let b = expected[name].toString();
    if (/worksheets\/sheet\d+\.xml$/.test(name)) b = inOrder(b);
    if (name === 'xl/workbook.xml') b = withNamesOf(b, a);
    if (a === b) return;
    let i = 0;
    while (a[i] === b[i]) i++;
    const from = Math.max(0, i - 120);
    expect(a.slice(from, i + 80), `${name} at ${i}`).to.equal(b.slice(from, i + 80));
  });
};

// files too slow for the original to be in every run
const SLOW = ['huge.xlsx', 'test-issue-1842.xlsx'];

exports.corpus = () =>
  fs
    .readdirSync(DATA)
    .filter(name => name.endsWith('.xlsx') && !SLOW.includes(name))
    .map(name => ({name, buffer: fs.readFileSync(path.join(DATA, name))}));

// The WorkbookReader of ExcelJS has faults that show only at times: it breaks characters that lie
// in two chunks, it can lose the files after a sheet, and it removes a temporary file before it
// opens it. This one gets each file as one chunk, waits for the real end of the zip, and removes
// its files later.
exports.originalReader = () => {
  const root = path.dirname(require.resolve('exceljs-original/package.json'));
  const mine = name => name.startsWith(root + path.sep) && !name.startsWith(path.join(root, 'node_modules'));
  const cached = Object.keys(require.cache).filter(mine).map(name => [name, require.cache[name]]);
  const forget = () => Object.keys(require.cache).filter(mine).forEach(name => delete require.cache[name]);
  forget();
  const replace = (name, change) => {
    const file = path.join(root, 'lib/utils', name);
    require(file); // eslint-disable-line import/no-dynamic-require
    require.cache[file].exports = change(require.cache[file].exports);
  };
  const all = async stream => {
    const chunks = [];
    for await (const chunk of stream) chunks.push(chunk);
    return Buffer.concat(chunks);
  };
  replace('parse-sax.js', parseSax => async function*(stream) {
    yield* parseSax([await all(stream)]);
  });
  replace('iterate-stream.js', () => async function*(stream) {
    if (!stream.readableObjectMode) {
      yield await all(stream);
      return;
    }
    const waiting = [];
    let wake = () => {};
    const wait = () =>
      new Promise(resolve => {
        wake = resolve;
        setTimeout(resolve, 50);
      });
    let error;
    let isEnd = false;
    stream.on('data', item => waiting.push(item) && wake());
    stream.on('error', e => {
      error = e;
      wake();
    });
    stream.on('end', () => {
      isEnd = true;
      wake();
    });
    for (;;) {
      if (error) throw error;
      if (waiting.length) yield waiting.shift();
      else if (isEnd && !stream.readableLength) return;
      else await wait();
    }
  });
  // eslint-disable-next-line import/no-dynamic-require, node/no-extraneous-require
  const tmp = require(require.resolve('tmp', {paths: [root]}));
  const {file} = tmp;
  tmp.setGracefulCleanup();
  tmp.file = done =>
    file((error, name, fd, remove) => done(error, name, fd, () => setTimeout(remove, 5000).unref()));
  const reader = require(path.join(root, 'lib/stream/xlsx/workbook-reader.js')); // eslint-disable-line import/no-dynamic-require
  forget();
  cached.forEach(([name, module]) => {
    require.cache[name] = module;
  });
  return reader;
};
