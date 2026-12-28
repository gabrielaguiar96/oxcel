// The sheets with macros of Excel 4.0, and the dialogs. An .xlsm has almost the same in them as in a
// worksheet, but as a part of another kind. So a workbook of their own writes them as worksheets, and what
// comes out of it is here as if it came from a file. See ../xlsx/keep/macro-sheets.js
const Workbook = require('../doc/workbook');
const zip = require('../engine/zip');
const RelType = require('../xlsx/rel-type');
const {Package} = require('../xlsx/preserve-read');
const {relsNameOf} = require('../xlsx/targets');
const {readMacroSheet} = require('../xlsx/keep/macro-sheets');
const SharedStringsXform = require('../xlsx/xform/strings/shared-strings-xform');
const StylesXform = require('../xlsx/xform/style/styles-xform');

const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const asMacros = xml =>
  xml.replace('<worksheet ', `<xm:macrosheet xmlns:xm="${XM}" `).replace(/<\/worksheet>\s*$/, '</xm:macrosheet>');
// a dialog has no cells
const asDialog = xml =>
  xml
    .replace('<worksheet ', '<dialogsheet ')
    .replace(/<\/worksheet>\s*$/, '</dialogsheet>')
    .replace(/<dimension [^>]*>/, '')
    .replace(/<sheetData\/>|<sheetData><\/sheetData>/, '');
const KINDS = {
  macros: {
    kind: 'macrosheet',
    Type: RelType.Macrosheet,
    contentType: 'application/vnd.ms-excel.macrosheet+xml',
    change: asMacros,
  },
  // with the words of a country
  intlMacros: {
    kind: 'macrosheet',
    Type: RelType.IntlMacrosheet,
    contentType: 'application/vnd.ms-excel.intlmacrosheet+xml',
    change: asMacros,
  },
  dialog: {
    kind: 'dialogsheet',
    Type: RelType.Dialogsheet,
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml',
    change: asDialog,
  },
};

const nameIn = (kind, n) => `xl/${kind}s/sheet${n}.xml`;

const unzip = async bytes => {
  const entries = zip.list(bytes);
  const parts = await Promise.all(entries.map(entry => zip.unpack(entry)));
  return new Map(entries.map(({name}, i) => [name, parts[i]]));
};

const parse = async (xform, data) => {
  if (data) await xform.parseStream([data]);
  return xform;
};

const change = (parts, name, work) => parts.set(name, Buffer.from(work(parts.get(name).toString())));

// `book` is the model of a workbook with only these sheets, `finish` does the rest once they are in it,
// and `kinds` has the one of each: `macros`, `intlMacros` or `dialog`. Gives {part, kind, Type} for each
const otherSheetsOf = async (book, {kinds: names, codeNames, finish}) => {
  const workbook = new Workbook();
  // the name of a sheet in the code of VBA is only in a file with macros
  const hasCode = codeNames.some(Boolean);
  if (hasCode) book.preserved.codeName = 'ThisWorkbook';
  workbook.model = book;
  finish(workbook);
  const bytes = await workbook.xlsx.writeBuffer({macros: hasCode, zip: {compression: 'STORE'}});
  const parts = await unzip(bytes);

  const kinds = names.map(name => KINDS[name]);
  const typeOf = (i, kind, contentType) => `PartName="/${nameIn(kind, i + 1)}" ContentType="${contentType}"`;
  change(parts, '[Content_Types].xml', text =>
    kinds.reduce(
      (all, {contentType, kind}, i) => all.replace(typeOf(i, 'worksheet', WORKSHEET), typeOf(i, kind, contentType)),
      text
    )
  );
  kinds.forEach(({kind, change: changeSheet}, i) => {
    const [from, to] = ['worksheet', kind].map(folder => nameIn(folder, i + 1));
    change(parts, from, changeSheet);
    [[from, to], [from, to].map(relsNameOf)].forEach(([before, after]) => {
      if (parts.has(before)) parts.set(after, parts.get(before));
    });
  });

  const strings = await parse(new SharedStringsXform(), parts.get('xl/sharedStrings.xml'));
  const styles = await parse(new StylesXform(), parts.get('xl/styles.xml'));
  // the pictures are those of the workbook, that has each one once
  const {media} = book;
  const mediaIndex = {};
  media.forEach(({name, extension}, i) => (mediaIndex[`${name}.${extension}`] = i));
  const pack = new Package([...parts.keys()], name => parts.get(name), {media, mediaIndex});
  const sheets = [];
  // it can only load one at a time
  for (const [i, {kind, Type}] of kinds.entries()) {
    // eslint-disable-next-line no-await-in-loop
    const part = await pack.load(nameIn(kind, i + 1), kind);
    if (!part) throw new Error('A sheet has a part that is not there');
    if (kind === 'macrosheet') {
      part.cells = readMacroSheet(
        part.data.toString(),
        number => strings.getString(number),
        number => styles.getStyleModel(number)
      );
    }
    sheets.push({part, kind, Type});
  }
  return sheets;
};

module.exports = otherSheetsOf;
