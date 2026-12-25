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

exports.expectSameParts = (actual, expected) => {
  expect(Object.keys(actual)).to.deep.equal(Object.keys(expected));
  Object.keys(expected).forEach(name => {
    if (actual[name].equals(expected[name])) return;
    const a = actual[name].toString();
    const b = expected[name].toString();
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
