// Tables: what Excel accepts, tables of a file, and changes to them.
const {SHEET, TABLE, load, patch, xmlOf} = require('./patch');

const ExcelJS = verquire('exceljs');

const STYLES = 'xl/styles.xml';

// a workbook with a table at B2: `a` and `b`, and two rows
const book = (options = {}) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'B2',
    columns: [
      {name: 'a', filterButton: true},
      {name: 'b', filterButton: true},
    ],
    rows: [
      ['x', 1],
      ['y', 2],
    ],
    ...options,
  });
  return {workbook, sheet, table};
};

// a file as Excel writes it
const file = async (tableXml, options, others) =>
  patch(await book(options).workbook.xlsx.writeBuffer(), {
    [TABLE]: () =>
      `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="B2:C4" totalsRowShown="0">${tableXml}</table>`,
    ...others,
  });
const FILTER = '<autoFilter ref="B2:C4"/>';
const COLUMNS = '<tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns>';
const STYLE = '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>';

const tableOf = async source => xmlOf(source, TABLE);
const attribute = (xml, name) => (new RegExp(` ${name}="([^"]*)"`).exec(xml) || [])[1];

describe('tables', () => {
  describe('of a file stay the same when they are written', () => {
    it('with the defaults of Excel', async () => {
      const workbook = await load(await file(FILTER + COLUMNS + STYLE));
      const table = workbook.worksheets[0].getTable('Sales');
      expect(table.headerRow).to.equal(true);
      expect(table.getColumn(1).filterButton).to.equal(true);
      const xml = await tableOf(workbook);
      expect(attribute(xml, 'headerRowCount')).to.equal('1');
      expect(xml).to.contain('<autoFilter ref="B2:C4">');
      expect(xml).not.to.contain('hiddenButton="1"');
    });

    it('without a header, a filter and a style', async () => {
      const buffer = await patch(await file(COLUMNS), {[TABLE]: xml => xml.replace(' id=', ' headerRowCount="0" id=')});
      const xml = await tableOf(await load(buffer));
      expect(attribute(xml, 'headerRowCount')).to.equal('0');
      expect(xml).not.to.contain('autoFilter');
      expect(xml).not.to.contain('tableStyleInfo');
      expect(await tableOf(await load(await file(COLUMNS)))).not.to.contain('autoFilter');
    });

    it('with calculated columns', async () => {
      const columns =
        '<tableColumns count="3"><tableColumn id="1" name="a"><calculatedColumnFormula>Sales[[#This Row],[b]]*2</calculatedColumnFormula></tableColumn>' +
        '<tableColumn id="2" name="b" totalsRowFunction="custom"><calculatedColumnFormula array="1">1&lt;2</calculatedColumnFormula><totalsRowFormula>SUM(Sales[b])</totalsRowFormula></tableColumn>' +
        '<tableColumn id="3" name="c"><extLst><ext uri="x"><y/></ext></extLst></tableColumn></tableColumns>';
      const workbook = await load(await file(FILTER + columns + STYLE));
      const {columns: read} = workbook.worksheets[0].getTable('Sales').model;
      expect(read.map(({name}) => name)).to.deep.equal(['a', 'b', 'c']);
      expect(read[0].calculatedColumnFormula).to.equal('Sales[[#This Row],[b]]*2');
      const xml = await tableOf(workbook);
      expect(xml).to.contain('<calculatedColumnFormula>Sales[[#This Row],[b]]*2</calculatedColumnFormula></tableColumn>');
      expect(xml).to.contain(
        'name="b" totalsRowFunction="custom"><calculatedColumnFormula array="1">1&lt;2</calculatedColumnFormula><totalsRowFormula>SUM(Sales[b])</totalsRowFormula></tableColumn>'
      );
    });

    const FILTERS = {
      'above average': '<dynamicFilter type="aboveAverage" val="5"/>',
      'top 10': '<top10 val="1" filterVal="2"/>',
      icons: '<iconFilter iconSet="3Arrows" iconId="1"/>',
      dates: '<filters><filter val="1 &amp; 2"/><dateGroupItem year="2020" dateTimeGrouping="year"/></filters>',
      blanks: '<filters blank="1"/>',
      'two conditions': '<customFilters and="1"><customFilter val="1" operator="greaterThan"/><customFilter val="5" operator="lessThan"/></customFilters>',
    };
    Object.keys(FILTERS).forEach(name => {
      it(`with a filter: ${name}`, async () => {
        const filter = `<autoFilter ref="B2:C4"><filterColumn colId="1">${FILTERS[name]}</filterColumn><sortState ref="B3:C4"><sortCondition ref="B3:B4"/></sortState></autoFilter>`;
        const xml = await tableOf(await load(await file(filter + COLUMNS + STYLE)));
        expect(xml).to.contain(
          `<filterColumn colId="0" hiddenButton="0"/><filterColumn colId="1" hiddenButton="0">${FILTERS[name]}</filterColumn></autoFilter>`
        );
      });
    });

    it('with the styles of its columns, and a filter by colour', async () => {
      const filter = '<autoFilter ref="B2:C4"><filterColumn colId="1"><colorFilter dxfId="1"/></filterColumn></autoFilter>';
      const columns = COLUMNS.replace('name="a"', 'name="a" dataDxfId="2"');
      const dxf = color => `<dxf><font><color rgb="${color}"/></font><numFmt numFmtId="170" formatCode="0.0"/></dxf>`;
      const buffer = await file(filter + columns + STYLE, {}, {
        [STYLES]: xml => xml.replace(/<dxfs[^>]*>/, `<dxfs count="3">${dxf('FF000001')}${dxf('FF000002')}${dxf('FF000003')}</dxfs>`),
      });
      const written = await (await load(buffer)).xlsx.writeBuffer();
      expect(await xmlOf(written, STYLES)).to.contain('formatCode="0.0"/></dxf>');
      const colors = (await xmlOf(written, STYLES)).match(/<dxf>.*?<\/dxf>/g).map(xml => attribute(xml, 'rgb'));
      const xml = await tableOf(written);
      expect(colors[attribute(xml, 'dataDxfId')]).to.equal('FF000003');
      expect(colors[/colorFilter dxfId="(\d+)"/.exec(xml)[1]]).to.equal('FF000002');
      expect(xml).not.to.contain(' dxfId="2"');
    });
  });

  it('write the style of a column under the name that Excel knows', async () => {
    const {workbook} = book({columns: [{name: 'a', style: {font: {bold: true}}}, {name: 'b'}]});
    expect(await tableOf(workbook)).to.contain('<tableColumn id="1" name="a" totalsRowLabel="Total" dataDxfId="0"/>');
  });

  it('have no filter without a header', async () => {
    const {workbook} = book({headerRow: false});
    expect(await tableOf(workbook)).not.to.contain('autoFilter');
  });

  it('without rows have an empty one, as in Excel', async () => {
    const {workbook, sheet, table} = book({rows: [], totalsRow: true});
    let xml = await tableOf(workbook);
    expect(attribute(xml, 'ref')).to.equal('B2:C4');
    expect(xml).to.contain('<autoFilter ref="B2:C3">');
    expect(sheet.getCell('B4').value).to.equal('Total');
    table.addRow(['z', 3]);
    table.commit();
    xml = await tableOf(workbook);
    expect(attribute(xml, 'ref')).to.equal('B2:C4');
    expect([sheet.getCell('B3').value, sheet.getCell('B4').value, sheet.getCell('B5').value]).to.deep.equal(['z', 'Total', null]);
    table.removeRows(0);
    table.totalsRow = false;
    table.commit();
    expect(attribute(await tableOf(workbook), 'ref')).to.equal('B2:C3');
    expect([sheet.getCell('B3').value, sheet.getCell('B4').value]).to.deep.equal([null, null]);
  });

  it('can have a line break in a header', async () => {
    const {workbook} = book({columns: [{name: 'one\r\ntwo'}, {name: 'b\nc'}]});
    const xml = await tableOf(workbook);
    expect(xml).to.contain('name="one&#10;two"');
    expect(xml).to.contain('name="b&#10;c"');
    const other = await load(await file(FILTER + COLUMNS.replace('name="a"', 'name="one_x000a_two"') + STYLE));
    expect(other.worksheets[0].getTable('Sales').getColumn(0).name).to.equal('one\ntwo');
    expect(await xmlOf(workbook, SHEET)).to.contain('tableParts');
  });

  describe('have names that Excel takes', () => {
    const namesOf = async (workbook, count) => {
      const buffer = await workbook.xlsx.writeBuffer();
      const names = [];
      for (let i = 1; i <= count; i++) {
        const xml = await xmlOf(buffer, `xl/tables/table${i}.xml`);
        names.push([attribute(xml, 'name'), attribute(xml, 'displayName')]);
      }
      return names;
    };
    const totals = {totalsRow: true, columns: [{name: 'a'}, {name: 'b', totalsRowFunction: 'sum'}]};

    it('without spaces and signs, and not like a cell', async () => {
      const names = {'My-Table': 'My_Table', 'a b\nc': 'a_b_c', '1': '_1', Q1: '_Q1', xfd100: '_xfd100', R1C1: '_R1C1', c: '_c', '.x': '_.x', 'Preço_1.b': 'Preço_1.b', T: 'T', Table1: 'Table1'};
      for (const name of Object.keys(names)) {
        const {workbook, sheet} = book({name, ...totals});
        expect(await namesOf(workbook, 1)).to.deep.equal([[names[name], names[name]]]);
        expect(sheet.getCell('C5').value.formula).to.equal(`SUBTOTAL(109,${names[name]}[b])`);
        expect(sheet.getTable(name).name).to.equal(name);
      }
    });

    it('with a displayName of the user', async () => {
      const {workbook, sheet, table} = book({displayName: 'My Test Table', ...totals});
      expect(await namesOf(workbook, 1)).to.deep.equal([['Sales', 'My_Test_Table']]);
      expect(sheet.getCell('C5').value.formula).to.equal('SUBTOTAL(109,My_Test_Table[b])');
      table.displayName = 'Other';
      expect(table.displayName).to.equal('Other');
      expect(await namesOf(workbook, 1)).to.deep.equal([['Sales', 'Other']]);
      expect(sheet.getCell('C5').value.formula).to.equal('SUBTOTAL(109,Other[b])');
    });

    it('only once in a file', async () => {
      const {workbook, sheet} = book(totals);
      const other = workbook.addWorksheet('Other');
      other.addTable({name: 'SALES', ref: 'A1', ...totals, rows: [[1, 2]]});
      expect(other.getCell('B3').value.formula).to.equal('SUBTOTAL(109,SALES2[b])');
      expect(other.getTable('SALES').name).to.equal('SALES');
      workbook.addWorksheet('Copy').model = {...sheet.model, name: 'Copy'};
      expect(await namesOf(workbook, 3)).to.deep.equal([['Sales', 'Sales'], ['SALES2', 'SALES2'], ['Sales3', 'Sales3']]);
    });

    it('also after a new name', async () => {
      const {workbook, sheet, table} = book({name: 'a b', ...totals});
      table.name = 'New';
      expect(table.displayName).to.equal('New');
      expect(await namesOf(workbook, 1)).to.deep.equal([['New', 'New']]);
      expect(sheet.getCell('C5').value.formula).to.equal('SUBTOTAL(109,New[b])');
    });

    it('for the columns too', async () => {
      const foo = {name: 'foo'};
      const {workbook, sheet} = book({columns: [foo, foo, {name: 'Foo'}, {name: 'foo2'}], rows: [[1, 2, 3, 4]]});
      expect((await tableOf(workbook)).match(/<tableColumn [^>]*name="[^"]*"/g).map(xml => attribute(xml, 'name'))).to.deep.equal(['foo', 'foo3', 'Foo4', 'foo2']);
      expect(sheet.getRow(2).values.slice(2)).to.deep.equal(['foo', 'foo3', 'Foo4', 'foo2']);
      expect(foo.name).to.equal('foo');
    });
  });

  it('have a theme that can change', async () => {
    const {workbook, table} = book();
    expect(table.theme).to.equal('TableStyleMedium2');
    table.theme = 'TableStyleDark3';
    expect(await tableOf(workbook)).to.contain('<tableStyleInfo name="TableStyleDark3"');
  });
});
