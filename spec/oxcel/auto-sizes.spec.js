// A row that Excel made as high as its text, and a column that nobody made wider. The file says so with no `customHeight`
// and no `customWidth`. If they come out fixed, the row does not grow any more when somebody changes the text.
const fs = require('fs');
const path = require('path');
const {SHEET, load, patch, xmlOf} = require('./patch');

const ExcelJS = verquire('exceljs');
const {engine} = verquire('engine');

const ROWS =
  '<row r="1" ht="30"><c r="A1"><v>1</v></c></row>' +
  '<row r="2" ht="40" customHeight="1"><c r="A2"><v>2</v></c></row>' +
  '<row r="3" ht="50" customHeight="0" outlineLevel="1"><c r="A3"><v>3</v></c></row>' +
  '<row r="4" ht="60"/>' +
  '<row r="5"><c r="A5"><v>5</v></c></row>';
const COLS =
  '<cols><col min="1" max="1" width="20"/><col min="2" max="2" width="20" customWidth="1"/>' +
  '<col min="3" max="4" width="11.5" customWidth="false"/><col min="6" max="6" width="7" hidden="1"/></cols>';

const fileOf = async ({format = '<sheetFormatPr defaultRowHeight="12.75"/>', cols = COLS, rows = ROWS} = {}) => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('a').addRow([1]);
  return patch(await wb.xlsx.writeBuffer(), {
    [SHEET]: xml =>
      xml
        .replace(/<sheetFormatPr[^>]*>/, format)
        .replace('<sheetData>', `${cols}<sheetData>`)
        .replace(/<sheetData>.*<\/sheetData>/, `<sheetData>${rows}</sheetData>`),
  });
};

const tags = (xml, name) => xml.match(new RegExp(`<${name} [^>]*>`, 'g')) || [];
const numberOf = (tag, name) => +(new RegExp(` ${name}="([^"]*)"`).exec(tag) || [])[1];
const isFixed = tag => / custom(Height|Width)="(1|true)"/.test(tag);
// {number: 'height auto'} or {number: 'height fixed'}
const sizes = (xml, name, from, size) =>
  Object.fromEntries(
    tags(xml, name)
      .filter(tag => numberOf(tag, size))
      .map(tag => [numberOf(tag, from), `${numberOf(tag, size)} ${isFixed(tag) ? 'fixed' : 'auto'}`])
  );
const heights = async wb => sizes(await xmlOf(wb), 'row', 'r', 'ht');
const widths = async wb => sizes(await xmlOf(wb), 'col', 'min', 'width');
const usual = async wb => tags(await xmlOf(wb), 'sheetFormatPr')[0];

describe('sizes that are not fixed', () => {
  it('stay so in the file', async () => {
    const wb = await load(await fileOf());
    expect(await heights(wb)).to.deep.equal({1: '30 auto', 2: '40 fixed', 3: '50 auto', 4: '60 auto'});
    expect(await widths(wb)).to.deep.equal({1: '20 auto', 2: '20 fixed', 3: '11.5 auto', 6: '7 auto'});
    expect(await usual(wb)).to.match(/ defaultRowHeight="12.75"/).and.not.match(/customHeight/);
  });

  it('stay so if only the values change, and are fixed after a new size', async () => {
    const wb = await load(await fileOf());
    const [ws] = wb.worksheets;
    ws.getCell('A1').value = 'a long text';
    ws.getRow(3).height = 51;
    ws.getColumn(1).width = 21;
    ws.getColumn(2).width = 22;
    ws.properties.defaultRowHeight = 18;
    expect(await heights(wb)).to.deep.equal({1: '30 auto', 2: '40 fixed', 3: '51 fixed', 4: '60 auto'});
    expect(await widths(wb)).to.deep.equal({1: '21 fixed', 2: '22 fixed', 3: '11.5 auto', 6: '7 auto'});
    expect(await usual(wb)).to.match(/ defaultRowHeight="18"/).and.match(/ customHeight="1"/);
  });

  it('move with their rows and columns, and a copy has them too', async () => {
    const wb = await load(await fileOf());
    const [ws] = wb.worksheets;
    ws.insertRow(1, ['new']);
    ws.duplicateRow(2, 1, true);
    ws.spliceColumns(1, 0, []);
    expect(await heights(wb)).to.deep.equal({2: '30 auto', 3: '30 auto', 4: '40 fixed', 5: '50 auto', 6: '60 auto'});
    expect(await widths(wb)).to.deep.equal({2: '20 auto', 3: '20 fixed', 4: '11.5 auto', 7: '7 auto'});
  });

  it('go to another sheet with the model', async () => {
    const [from] = (await load(await fileOf())).worksheets;
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('b').model = from.model;
    expect(await heights(wb)).to.deep.equal({1: '30 auto', 2: '40 fixed', 3: '50 auto', 4: '60 auto'});
    expect(await widths(wb)).to.deep.equal({1: '20 auto', 2: '20 fixed', 3: '11.5 auto', 6: '7 auto'});
  });

  it('are the same after two times', async () => {
    const once = await (await load(await fileOf())).xlsx.writeBuffer();
    const wb = await load(once);
    expect(await xmlOf(wb)).to.equal(await xmlOf(once));
  });

  it('of a new workbook are fixed, as in ExcelJS', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('a', {properties: {defaultRowHeight: 20}});
    ws.addRow([1]).height = 33;
    ws.getColumn(1).width = 30;
    expect(await heights(wb)).to.deep.equal({1: '33 fixed'});
    expect(await widths(wb)).to.deep.equal({1: '30 fixed'});
    expect(await usual(wb)).to.match(/ defaultRowHeight="20"/).and.match(/ customHeight="1"/);
  });

  // `defaultRowHeight` must be there, and ExcelJS wrote only `customHeight="1"`
  it('of a file that does not say the usual height', async () => {
    const without = await load(await fileOf({format: ''}));
    expect(await usual(without)).to.equal(undefined);
    without.worksheets[0].properties.defaultColWidth = 12;
    expect(await usual(without)).to.match(/ defaultRowHeight="15"/).and.not.match(/customHeight/);
    const wb = await load(await fileOf({format: '<sheetFormatPr baseColWidth="10"/>'}));
    expect(await usual(wb)).to.match(/ defaultRowHeight="15"/).and.not.match(/customHeight/);
    const own = await load(await fileOf({format: '<sheetFormatPr defaultRowHeight="20" customHeight="1"/>'}));
    expect(await usual(own)).to.match(/ defaultRowHeight="20"/).and.match(/ customHeight="1"/);
  });

  it('are in the files of the tests as they were', async () => {
    const dir = path.join(__dirname, '../integration/data');
    const files = fs.readdirSync(dir).filter(name => /\.xlsx$/.test(name) && fs.statSync(path.join(dir, name)).size < 1e5);
    let seen = 0;
    for (const name of files) {
      const source = fs.readFileSync(path.join(dir, name));
      const wb = await load(source).catch(() => undefined);
      const before = wb && (await xmlOf(source));
      // the first sheet of the workbook must be the first part
      if (!before || wb.worksheets.length !== 1) continue;
      const after = await xmlOf(wb);
      expect(sizes(after, 'row', 'r', 'ht'), name).to.deep.equal(sizes(before, 'row', 'r', 'ht'));
      if (/<sheetFormatPr [^>]*defaultRowHeight/.test(before)) {
        const [a, b] = [after, before].map(xml => isFixed(tags(xml, 'sheetFormatPr')[0]) && !/defaultRowHeight="15"/.test(xml));
        expect(a, name).to.equal(b);
      }
      seen++;
    }
    expect(seen).to.be.above(10);
  });
});

if (engine && engine.name === 'rust') {
  // Excel says in an .xls too if a size is fixed
  describe('sizes of an .xls that are not fixed', () => {
    it('stay so in the .xlsx', async () => {
      const X = require('./xls-file');
      const {u16, cat, record} = X;
      const row = (number, height, flags) => record(0x208, cat(u16(number, 0, 1, height * 20, 0, 0, flags, 15)));
      const column = (number, width, flags) => record(0x7d, cat(u16(number, number, width * 256, 15, flags, 0)));
      const bytes = X.file([
        record(0x225, u16(0, 17 * 20)),
        column(0, 20, 0),
        column(1, 20, 2),
        row(0, 30, 0x100),
        row(1, 40, 0x140),
        row(2, 17, 0x100),
        X.number(0, 0, 1),
      ]);
      const wb = await load(bytes);
      expect(await heights(wb)).to.deep.equal({1: '30 auto', 2: '40 fixed'});
      expect(await widths(wb)).to.deep.equal({1: '20 auto', 2: '20 fixed'});
      expect(await usual(wb)).to.match(/ defaultRowHeight="17"/).and.not.match(/customHeight/);
    });
  });
}
