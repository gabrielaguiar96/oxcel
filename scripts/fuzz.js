// Breaks workbooks at random and reads them with ExcelJS and with oxcel:
//   OXCEL_ENGINE=rust node scripts/fuzz.js [first seed] [how many]
// Whatever ExcelJS does with a broken file, oxcel must do too, and the process must survive.
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const Original = require('exceljs-original');
require('../spec/oxcel/corrected');
const ExcelJS = require('../lib/exceljs.nodejs');
const engines = require('../lib/engine');
const {known: withoutKnown} = require('../spec/oxcel/known-changes');

const DATA = path.join(__dirname, '../spec/integration/data');
// small files with many rows
const SLOW = ['huge.xlsx', 'test-issue-1842.xlsx'];
const TOKENS = ['<', '>', '"', "'", '&', '/', '<c', '<c r="A1">', '</c>', '<v>', '</v>', '<row', '</row>', '<row r="3">', '<sheetData>', '</sheetData>', '<!--', '-->', '<![CDATA[', ']]>', '&#x0;', '&amp;', '&lt', ' r="ZZZZ9"', ' r=""', ' s="99999"', ' t="s"', ' t="inlineStr"', '<is><t>x</t></is>', '-1', '1e999', 'NaN', '\0', '\u00e9', '<si>', '</si>', '<t>', '</t>', '<r>', '<f>', '<f t="shared" si="0"/>', '<x:c/>', '<?x?>', '99999999999'];

const random = seed => () => {
  seed += 0x6d2b79f5;
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
  // eslint-disable-next-line operator-assignment
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
};

const change = (text, next) => {
  const at = Math.floor(next() * text.length);
  const length = Math.floor(next() * (next() < 0.5 ? 4 : 60));
  switch (Math.floor(next() * 6)) {
    case 0:
      return text.slice(0, at);
    case 1:
      return text.slice(0, at) + text.slice(at + length);
    case 2:
      return text.slice(0, at + length) + text.slice(at);
    case 3: {
      // a tag or an attribute that is not there
      const tag = text.indexOf('<', at);
      const end = text.indexOf('>', tag);
      return tag < 0 || end < 0 ? text : text.slice(0, tag) + text.slice(end + 1);
    }
    default: {
      const token = TOKENS[Math.floor(next() * TOKENS.length)];
      return text.slice(0, at) + token + text.slice(next() < 0.5 ? at : at + token.length);
    }
  }
};

const VALUES = ['', '0', '1', '2', '3', '14', '-1', '1.5', '1e3', '007', ' 5 ', '99999999999', 'A1', 'B2', 'C$3', 'a1', 'AAA1', 'XFD1048576', 'A1:B2', 's', 'str', 'b', 'e', 'n', 'd', 'inlineStr', 'shared', 'array', 'true', 'false', '#N/A', '2020-01-02', 'x &amp; y', '&#233;', '&#x1F600;', '_x000D_', 'a\nb', '\r\n', '\u00e9\u{1F600}', ' x '];
const ELEMENTS = ['<v>1</v>', '<v></v>', '<v/>', '<f>A1+1</f>', '<f/>', '<f t="shared" si="0"/>', '<f t="shared" ref="A1:A3" si="0">B1</f>', '<f t="array" ref="A1">B1</f>', '<is><t>x</t></is>', '<is><r><t>x</t></r></is>', '<is/>', '<t>y</t>', '<c r="D1" s="1"/>', '<c r="D1"><v>5</v></c>', '<c><v>5</v></c>', '<row r="2"/>', '<row/>', '<row r="9" ht="20" hidden="1" s="1" outlineLevel="2"/>', '<si/>', '<si><t/></si>', '<si><t>z</t></si>', '<si><r><t>a</t></r><r><rPr><b/></rPr><t>b</t></r></si>', '<!-- x -->', '<x/>', '<extLst/>', '\n  ', 'text'];

// the XML is still well formed, but it says something else
const alter = (text, next) => {
  const pick = list => list[Math.floor(next() * list.length)];
  const kind = Math.floor(next() * 5);
  if (kind === 0) {
    const all = [...text.matchAll(/>[^<>]*<\/[vtf]>/g)];
    if (!all.length) return text;
    const {index, 0: old} = pick(all);
    return `${text.slice(0, index)}>${pick(VALUES)}${old.slice(old.indexOf('<'))}${text.slice(index + old.length)}`;
  }
  if (kind < 3) {
    // an attribute of a cell or a row, else any
    const all = [...text.matchAll(next() < 0.7 ? /<(?:c|row|f)( [^<>]*?)\/?>/g : /<[\w:]+( [^<>]*?)\/?>/g)];
    if (!all.length) return text;
    const {index, 0: old, 1: attributes} = pick(all);
    const list = attributes.match(/[\w:.-]+="[^"]*"/g) || [];
    const at = Math.floor(next() * list.length);
    const name = (list[at] || 't=').split('=')[0];
    if (kind === 1) list[at] = `${name}="${pick(VALUES)}"`;
    else if (next() < 0.5) list.splice(at, 1);
    else list.push(`${pick(['t', 's', 'r', 'ht', 'si', 'cm', 'x:y'])}="${pick(VALUES)}"`);
    const changed = old.replace(attributes, () => ` ${list.join(pick([' ', '  ', '\n']))}`);
    return text.slice(0, index) + changed + text.slice(index + old.length);
  }
  // an element that was not there
  const all = [...text.matchAll(/></g)];
  if (!all.length) return text;
  const {index} = pick(all);
  return text.slice(0, index + 1) + pick(ELEMENTS) + text.slice(index + 1);
};

const breakZip = (bytes, next) => {
  const copy = Buffer.from(bytes);
  if (next() < 0.2) return copy.subarray(0, Math.floor(next() * copy.length));
  const from = next() < 0.5 ? 0 : Math.max(0, copy.length - 400);
  for (let i = 0; i <= next() * 4; i++) copy[from + Math.floor(next() * (copy.length - from))] = Math.floor(next() * 256);
  return copy;
};

const breakPart = async (bytes, next) => {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files).filter(name => /\.(xml|rels)$/.test(name));
  const main = names.filter(name => /sheet\d*\.xml$|sharedStrings/.test(name));
  const list = next() < 0.85 ? main : names;
  const name = list[Math.floor(next() * list.length)];
  let text = await zip.file(name).async('string');
  const how = next() < 0.7 ? alter : change;
  for (let i = 0; i <= next() * 3; i++) text = how(text, next);
  zip.file(name, text);
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
};

// the order of the keys does not matter
const sorted = (key, all) => {
  const value = withoutKnown(key, all);
  return value && typeof value === 'object' && !Array.isArray(value)
    ? Object.fromEntries(Object.entries(value).sort(([x], [y]) => (x < y ? -1 : 1)))
    : value;
};

// ExcelJS drops the names that are not a list of ranges, and which sheet knows a name
const known = ({definedNames = [], ...model}) => ({
  ...model,
  definedNames: definedNames.filter(({formula}) => !formula).map(({name, ranges}) => ({name, ranges})),
});

const see = async (lib, bytes, warnings = []) => {
  let timer;
  const late = new Promise(resolve => {
    timer = setTimeout(() => resolve('never ends'), 5000);
  });
  const read = async () => {
    const wb = new lib.Workbook();
    try {
      await wb.xlsx.load(bytes);
      warnings.push(...(wb.warnings || []));
      return JSON.stringify([known(wb.model), wb.worksheets.map(ws => [ws.getSheetValues(), ws.dimensions.model])], sorted);
    } catch (error) {
      return `error: ${error.message}`;
    }
  };
  const result = await Promise.race([read(), late]);
  clearTimeout(timer);
  return result;
};

// in order, so that a seed is always the same file
const filesOf = () =>
  fs
    .readdirSync(DATA)
    .sort()
    .filter(name => name.endsWith('.xlsx') && !SLOW.includes(name) && fs.statSync(path.join(DATA, name)).size < 40000)
    .map(name => [name, fs.readFileSync(path.join(DATA, name))]);

const fuzz = async (first, count) => {
  const files = filesOf();
  const result = {same: 0, errors: 0, different: []};
  for (let seed = first; seed < first + count; seed++) {
    const next = random(seed);
    const [name, bytes] = files[Math.floor(next() * files.length)];
    let broken;
    try {
      broken = next() < 0.2 ? breakZip(bytes, next) : await breakPart(bytes, next);
    } catch (error) {
      continue;
    }
    const times = [Date.now()];
    if (process.env.FUZZ_TRACE) fs.writeSync(2, `${seed} ${name}`);
    const expected = await see(Original, broken);
    times.push(Date.now());
    if (process.env.FUZZ_TRACE) fs.writeSync(2, ` ${times[1] - times[0]}`);
    const warnings = [];
    const actual = await see(ExcelJS, broken, warnings);
    if (process.env.FUZZ_TRACE) fs.writeSync(2, ` ${Date.now() - times[1]} ${expected.length}\n`);
    if (expected.startsWith('error')) result.errors++;
    // a zip that lies about a size: both refuse it, but oxcel does so before it unpacks it
    const lies = expected.startsWith('error') && actual === 'error: The file has a part that is too big for a string';
    // a sheet without the rel of its picture, note or table: ExcelJS does not open the file
    const opens = /^error: (Cannot read prop|undefined is not an object).*(Target|comments)/.test(expected) && !actual.startsWith('error');
    // a part that is damaged. `damaged.spec.js` is about them: a file opens without it, or the error has its name
    const isError = expected.startsWith('error: ');
    const named = isError && actual.startsWith('error: The file is damaged: ');
    // no cell gets a text or a style that the file does not have
    const texts = /^error: The file is damaged: xl\/(sharedStrings|styles)\.xml/.test(actual);
    const isLess = isError && !actual.startsWith('error') && warnings.some(({feature}) => feature === 'parts');
    if (expected === actual || lies || opens || named || texts || isLess) result.same++;
    else {
      let i = 0;
      while (expected[i] === actual[i]) i++;
      const from = Math.max(0, i - 60);
      result.different.push({seed, name, expected: expected.slice(from, i + 80), actual: actual.slice(from, i + 80), broken});
    }
  }
  return result;
};

module.exports = Object.assign(fuzz, {random, filesOf, breakZip, breakPart});

if (require.main === module) {
  engines.strict = false;
  // two errors with different texts are not what this looks for
  process.env.OXCEL_MAX_UNPACKED_MB = 1e6;
  const [first = 1, count = 1000] = process.argv.slice(2).map(Number);
  fuzz(first, count).then(({same, errors, different}) => {
    different.slice(0, +process.env.FUZZ_SHOW || 12).forEach(({seed, name, expected, actual}) => console.log(`${seed} ${name}\n  exceljs ${expected}\n  oxcel   ${actual}`));
    console.log(`${same} the same (${errors} are errors), ${different.length} different`);
    process.exit(different.length ? 1 : 0);
  });
}
