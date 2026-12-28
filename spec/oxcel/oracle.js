// Tools to compare with the original ExcelJS.
const fs = require('fs');
const Module = require('module');
const path = require('path');
const JSZip = require('jszip');
const correctAll = require('./corrected');
const {withoutKnownChanges} = require('./known-changes');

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
  'sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst'.split(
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
    const a = withoutKnownChanges(name, actual);
    let b = withoutKnownChanges(name, expected);
    if (/worksheets\/sheet\d+\.xml$/.test(name)) b = inOrder(b);
    if (name === 'xl/workbook.xml') b = withNamesOf(b, a);
    if (a === b) return;
    let i = 0;
    while (a[i] === b[i]) i++;
    const from = Math.max(0, i - 120);
    expect(a.slice(from, i + 80), `${name} at ${i}`).to.equal(b.slice(from, i + 80));
  });
};

// ExcelJS loses what it does not know. To give the same file as it, forget what came with the file
exports.forget = wb => {
  delete wb._preserved;
  delete wb._nameless;
  wb.worksheets.forEach(ws => {
    delete ws._preserved;
    Object.values(ws.tables).forEach(({table}) => {
      delete table.preserved;
      table.columns.forEach(column => delete column.preserved);
    });
  });
  return wb;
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
  // Faults of ExcelJS with their own tests, put right here
  const correct = (name, changes) => {
    const file = path.join(root, 'lib/stream/xlsx', name);
    const module = new Module(file);
    module.filename = file;
    module.paths = Module._nodeModulePaths(path.dirname(file));
    let text = fs.readFileSync(file, 'utf8');
    changes.forEach(([from, to]) => {
      if (!text.includes(from)) throw new Error(`${name} has no ${from}`);
      text = text.replace(from, to);
    });
    require.cache[file] = module;
    module._compile(text, file);
    module.loaded = true;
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
  // eslint-disable-next-line import/no-dynamic-require
  correctAll(name => require(path.join(root, 'lib', name)));
  // rows without a number and cells without an address
  const textOf = "utils.xmlDecode(c.v.text).replace(/_x([0-9A-Fa-f]{4})_/g, (_, code) => String.fromCharCode(parseInt(code, 16)))";
  correct('worksheet-reader.js', [
    // _x000D_ in the text of a cell
    ['cellValue.result = utils.xmlDecode(c.v.text);', `cellValue.result = ${textOf};`],
    ['cell.value = utils.xmlDecode(c.v.text);', `cell.value = ${textOf};`],
    ['cellValue.result = parseFloat(c.v.text);', "cellValue.result = c.t === 'e' ? {error: c.v.text} : c.t === 'b' ? parseInt(c.v.text, 10) !== 0 : parseFloat(c.v.text);"],
    ['Column.fromModel(cols)', 'Column.fromModel(this, cols)'],
    ["                      case 'b':\n", "                      case 'd':\n                        cell.value = utils.parseIsoDate(c.v.text);\n                        break;\n                      case 'b':\n"],
    // all the parts of a text in the cell, and nothing around them
    ["              case 'is':\n              case 't':\n                if (c) {\n                  current = c.v = {text: ''};", "              case 'is':\n                if (c) c.v = {text: ''};\n                break;\n              case 'rPh':\n                if (c) c.phonetic = true;\n                break;\n              case 't':\n                if (c && !c.phonetic) {\n                  current = c.v = c.v || {text: ''};"],
    ["            switch (node.name) {\n              case 'cols':\n                inCols = false;", "            switch (node.name) {\n              case 't':\n                current = null;\n                break;\n              case 'cols':\n                inCols = false;"],
    [
      'const r = parseInt(node.attributes.r, 10);',
      'const r = node.attributes.r ? parseInt(node.attributes.r, 10) : (this._lastRow || 0) + 1; this._lastRow = r; this._lastCol = 0;',
    ],
    ['ref: node.attributes.r,', 'ref: node.attributes.r || colCache.encodeAddress(row.number, this._lastCol + 1),'],
    ['const address = colCache.decodeAddress(c.ref);', 'const address = colCache.decodeAddress(c.ref); this._lastCol = address.col;'],
  ]);
  correct('workbook-reader.js', [
    // a text before the parts of a string, and the phonetic text after them
    ["            case 'si':\n              font = null;", "            case 'r':\n              if (text) richText.push({font: null, text});\n              text = null;\n              break;\n            case 'rPh':\n              this._inPhonetic = true;\n              break;\n            case 'si':\n              font = null;"],
    ["            case 't':\n              text = null;", "            case 't':\n              if (!this._inPhonetic) text = null;"],
    ['          text = text ? text + value : value;', '          if (!this._inPhonetic) text = text ? text + value : value;'],
    ["            case 'si':\n              if (this.options", "            case 'rPh':\n              this._inPhonetic = false;\n              break;\n            case 'si':\n              if (this.options"],
    // _x000D_ in a text
    [
      "          switch (node.name) {\n            case 'r':",
      "          switch (node.name) {\n            case 't':\n              text = text && text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, code) => String.fromCharCode(parseInt(code, 16)));\n              break;\n            case 'r':",
    ],
    ['if (this.sharedStrings && this.workbookRels) {', "if (this.sharedStrings && this.workbookRels && this.model && (this.options.styles !== 'cache' || this.hasStyles)) {"],
    ['this.model.sheets', '(this.model || {}).sheets'],
    ['this.styles = new StyleManager();\n      await', 'this.styles = new StyleManager();\n      this.hasStyles = true;\n      await'],
    ['rel.Target === `worksheets/sheet${sheetNo}.xml`', 'rel.Target.replace(/^.xl./, "") === `worksheets/sheet${sheetNo}.xml`'], // eslint-disable-line no-template-curly-in-string
  ]);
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
