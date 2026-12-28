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

    it('with a total that is an array formula', async () => {
      const total = '<totalsRowFormula array="1">SUM(Sales[a]*2)</totalsRowFormula>';
      const columns =
        `<tableColumns count="3"><tableColumn id="1" name="a" totalsRowFunction="custom">${total}</tableColumn>` +
        '<tableColumn id="2" name="b"/><tableColumn id="3" name="c"/></tableColumns>';
      const workbook = await load(await file(FILTER + columns + STYLE));
      expect(workbook.worksheets[0].getTable('Sales').model.columns[0].totalsRowArray).to.equal(true);
      expect(await tableOf(workbook)).to.contain(total);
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

  it('a header that looks like the code of a character is the text of its cell', async () => {
    const name = 'a_x000a_b';
    const {workbook} = book({totalsRow: true, columns: [{name, totalsRowLabel: 'c_x0041_d'}, {name: 'b'}]});
    const xml = await tableOf(workbook);
    expect(xml).to.contain('name="a_x005F_x000a_b" totalsRowLabel="c_x005F_x0041_d"');
    const [column] = (await load(await workbook.xlsx.writeBuffer())).worksheets[0].getTable('Sales').table.columns;
    expect(column).to.include({name, totalsRowLabel: 'c_x0041_d'});
    const other = await load(await file(FILTER + COLUMNS.replace('name="a"', 'name="a" totalsRowLabel="one_x000a_two"') + STYLE));
    expect(other.worksheets[0].getTable('Sales').getColumn(0).totalsRowLabel).to.equal('one\ntwo');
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

    [true, false].forEach(totalsRow => it(`when others were there, have gone or have another name now, ${totalsRow ? 'with' : 'without'} totals`, () => {
      const {workbook, sheet, table} = book({...totals, totalsRow});
      const other = workbook.addWorksheet('Other');
      const add = name => other.addTable({name, ref: 'A1', ...totals, totalsRow, rows: [[1, 2]]}).displayName;
      expect(add('sales')).to.equal('sales2');
      // the same sheet has one table with a name, and the last one stays
      expect(add('sales')).to.equal('sales2');
      table.name = 'Costs';
      expect(add('costs')).to.equal('costs2');
      table.displayName = 'Stock';
      expect(add('stock')).to.equal('stock2');
      expect(add('Sales')).to.equal('Sales');
      other.removeTable('stock');
      expect(add('STOCK')).to.equal('STOCK2');
      workbook.removeWorksheet(sheet.id);
      other.removeTable('STOCK');
      expect(add('Stock')).to.equal('Stock');
      const last = workbook.addWorksheet('Last');
      last.model = {...other.model, id: last.id, name: 'Last'};
      last.removeTable('Stock');
      expect(last.addTable({name: 'costs', ref: 'H1', ...totals, rows: []}).displayName).to.equal('costs');
    }));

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

  it('give their columns a width', () => {
    const {sheet, table} = book({columns: [{name: 'a', width: 20}, {name: 'b'}]});
    expect(sheet.getColumn('B').width).to.equal(20);
    expect(sheet.getColumn('C').width).to.equal(undefined);
    table.getColumn(1).width = 30;
    table.commit();
    expect(sheet.getColumn('C').width).to.equal(30);
  });

  it('take changes in a sheet with the model of another one', () => {
    const {workbook, sheet, table} = book();
    const copy = workbook.addWorksheet('copy');
    copy.model = {...sheet.model, name: 'copy'};
    copy.getTable('Sales').addRow(['z', 5]);
    copy.getTable('Sales').commit();
    expect(copy.getCell('B5').value).to.equal('z');
    expect(sheet.getCell('B5').value).to.equal(null);
    expect(table.rows.length).to.equal(2);
  });

  describe('of a file', () => {
    // a title, the table with styles, a formula and a total, and something at the side
    const loaded = async (change = () => {}, xml = x => x) => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('S');
      sheet.getCell('B1').value = 'title';
      sheet.addTable({
        name: 'Sales',
        ref: 'B2',
        totalsRow: true,
        columns: [
          {name: 'who', totalsRowLabel: 'Sum', filterButton: true},
          {name: 'n', totalsRowFunction: 'sum', totalsRowResult: 3},
          {name: 'twice'},
        ],
        rows: [['x', 1], ['y', 2]],
      });
      sheet.fillFormula('D3:D4', 'C3*2+$B$1', [2, 4]);
      ['C3', 'C4'].forEach(address => (sheet.getCell(address).numFmt = '0.00'));
      sheet.getCell('C5').font = {bold: true};
      sheet.getCell('B2').value = {richText: [{text: 'w', font: {bold: true}}, {text: 'ho'}]};
      sheet.getCell('F4').value = 'side';
      change(sheet);
      const buffer = await patch(await workbook.xlsx.writeBuffer(), {[TABLE]: xml});
      const result = await load(buffer);
      return {workbook: result, sheet: result.worksheets[0], table: result.worksheets[0].getTable('Sales')};
    };
    const valuesOf = (sheet, from, to) => {
      const rows = [];
      for (let i = from; i <= to; i++) {
        rows.push(['B', 'C', 'D'].map(letter => {
          const cell = sheet.findCell(`${letter}${i}`);
          return cell ? cell.formula || cell.text || null : null;
        }));
      }
      return rows;
    };

    it('has its rows and properties', async () => {
      const {table} = await loaded();
      expect(table.ref).to.equal('B2');
      expect(table.columns.map(({name}) => name)).to.deep.equal(['who', 'n', 'twice']);
      expect(table.style.theme).to.equal('TableStyleMedium2');
      expect(table.rows.map(row => row.slice(0, 2))).to.deep.equal([['x', 1], ['y', 2]]);
      expect(table.rows[0][2].result).to.equal(2);
      expect(table.table.rows).to.equal(table.rows);
      expect(book().table.rows).to.deep.equal([['x', 1], ['y', 2]]);
      expect(book().table.columns.length).to.equal(2);
    });

    it('takes a row at the end', async () => {
      const {workbook, sheet, table} = await loaded();
      table.addRow(['z', 5, 7]);
      table.commit();
      expect(valuesOf(sheet, 1, 7)).to.deep.equal([
        ['title', null, null],
        ['who', 'n', 'twice'],
        ['x', '1', 'C3*2+$B$1'],
        ['y', '2', 'C4*2+$B$1'],
        ['z', '5', '7'],
        ['Sum', 'SUBTOTAL(109,Sales[n])', null],
        [null, null, null],
      ]);
      // like the row above, and the total takes its style along
      expect(sheet.getCell('C5').numFmt).to.equal('0.00');
      expect(sheet.getCell('C5').font).not.to.deep.equal({bold: true});
      expect(sheet.getCell('C6').font).to.deep.equal({bold: true});
      expect(sheet.getCell('C6').result).to.equal(undefined);
      expect(sheet.getCell('B2').value.richText.length).to.equal(2);
      expect(sheet.getCell('F4').value).to.equal('side');
      const xml = await tableOf(workbook);
      expect(attribute(xml, 'ref')).to.equal('B2:D6');
      expect(xml).to.contain('<autoFilter ref="B2:D5">');
      const [again] = (await load(await workbook.xlsx.writeBuffer())).worksheets;
      expect(again.getTable('Sales').rows.length).to.equal(3);
    });

    it('takes more than one change, with the cells as they are then', async () => {
      const {sheet, table} = await loaded();
      expect(table.rows.length).to.equal(2);
      sheet.getCell('C4').value = 20;
      table.addRow(['z', 5]);
      table.rows[0][1] = 10;
      table.commit();
      table.removeRows(0);
      table.addRow(['w', 6], 0);
      table.commit();
      expect(valuesOf(sheet, 2, 7)).to.deep.equal([
        ['who', 'n', 'twice'],
        ['w', '6', null],
        ['y', '20', 'C4*2+$B$1'],
        ['z', '5', null],
        ['Sum', 'SUBTOTAL(109,Sales[n])', null],
        [null, null, null],
      ]);
    });

    it('moves the formulas with their rows', async () => {
      const {workbook, sheet, table} = await loaded();
      table.addRow(['new', 0, null], 0);
      table.commit();
      expect(valuesOf(sheet, 3, 6)).to.deep.equal([
        ['new', '0', null],
        ['x', '1', 'C4*2+$B$1'],
        ['y', '2', 'C5*2+$B$1'],
        ['Sum', 'SUBTOTAL(109,Sales[n])', null],
      ]);
      await workbook.xlsx.writeBuffer();
      table.removeRows(0, 2);
      table.commit();
      expect(valuesOf(sheet, 3, 6)).to.deep.equal([
        ['y', '2', 'C3*2+$B$1'],
        ['Sum', 'SUBTOTAL(109,Sales[n])', null],
        [null, null, null],
        [null, null, null],
      ]);
      expect(sheet.getCell('C6').style).to.deep.equal({});
    });

    it('takes and loses columns, totals and the header', async () => {
      const {workbook, sheet, table} = await loaded();
      table.removeColumns(0);
      table.addColumn({name: 'n', totalsRowFunction: 'max', width: 30}, ['p', 'q'], 1);
      table.commit();
      expect(valuesOf(sheet, 2, 5)).to.deep.equal([
        ['n', 'n2', 'twice'],
        ['1', 'p', 'B3*2+$B$1'],
        ['2', 'q', 'B4*2+$B$1'],
        ['SUBTOTAL(109,Sales[n])', 'SUBTOTAL(104,Sales[n2])', null],
      ]);
      expect(sheet.getColumn(3).width).to.equal(30);
      table.totalsRow = false;
      table.headerRow = false;
      table.commit();
      expect(valuesOf(sheet, 2, 5)).to.deep.equal([
        ['1', 'p', 'B2*2+$B$1'],
        ['2', 'q', 'B3*2+$B$1'],
        [null, null, null],
        [null, null, null],
      ]);
      expect(attribute(await tableOf(workbook), 'ref')).to.equal('B2:D3');
      table.totalsRow = true;
      table.getColumn(1).name = 'other';
      table.commit();
      expect(valuesOf(sheet, 4, 4)).to.deep.equal([['SUBTOTAL(109,Sales[n])', 'SUBTOTAL(104,Sales[other])', null]]);
    });

    it('goes to another place', async () => {
      const {workbook, sheet, table} = await loaded();
      table.ref = 'C8';
      table.commit();
      expect(sheet.getCell('B2').value).to.equal(null);
      expect(sheet.getCell('C8').value.richText.length).to.equal(2);
      expect(sheet.getCell('E9').formula).to.equal('D9*2+$B$1');
      expect(sheet.getCell('D9').numFmt).to.equal('0.00');
      expect(table.ref).to.equal('C8');
      expect(attribute(await tableOf(workbook), 'ref')).to.equal('C8:E11');
    });

    it('does not write over other cells', async () => {
      const {sheet, table} = await loaded(ws => (ws.getCell('C6').value = 'below'));
      table.addRow(['z', 5]);
      expect(() => table.commit()).to.throw('There is no space for the table Sales: C6 is not empty');
      expect(valuesOf(sheet, 5, 6)).to.deep.equal([['Sum', 'SUBTOTAL(109,Sales[n])', null], [null, 'below', null]]);
      sheet.getCell('C6').value = null;
      table.commit();
      expect(valuesOf(sheet, 5, 6)).to.deep.equal([['z', '5', null], ['Sum', 'SUBTOTAL(109,Sales[n])', null]]);
    });

    it('fills the empty row of a table without data', async () => {
      const {workbook} = book({rows: []});
      const table = (await load(await workbook.xlsx.writeBuffer())).worksheets[0].getTable('Sales');
      expect(table.rows).to.deep.equal([]);
      table.addRow(['z', 5]);
      table.commit();
      expect(table.worksheet.getCell('B3').value).to.equal('z');
      expect(table.table.tableRef).to.equal('B2:C3');
    });

    it('is another table in a sheet with the same model', async () => {
      const {workbook, sheet, table} = await loaded();
      const copy = workbook.addWorksheet('copy');
      copy.model = {...sheet.model, name: 'copy'};
      copy.getTable('Sales').addRow(['z', 5]);
      copy.getTable('Sales').commit();
      expect(table.rows.length).to.equal(2);
      expect(copy.getCell('B5').value).to.equal('z');
      expect(sheet.getCell('B5').value).to.equal('Sum');
    });

    it('fills a calculated column', async () => {
      const formula = 'Sales[[#This Row],[n]]*2';
      const {sheet, table} = await loaded(undefined, xml =>
        xml.replace(/<tableColumn id="3"([^>]*?)\/?>(<\/tableColumn>)?/, `<tableColumn id="3"$1><calculatedColumnFormula>${formula}</calculatedColumnFormula></tableColumn>`)
      );
      expect(table.getColumn(2).calculatedColumnFormula).to.equal(formula);
      table.addRow(['z', 5]);
      table.addRow(['w', 6, null]);
      table.commit();
      expect(sheet.getCell('D5').formula).to.equal(formula);
      expect(sheet.getCell('D6').value).to.equal(null);
    });

    it('keeps the formulas that look at cells that go away or stay', async () => {
      const {workbook, sheet, table} = await loaded(ws => {
        // a shared formula that goes out of the table
        ws.fillFormula('D3:E4', 'C3*2', [2, 4, 4, 8]);
        ws.getCell('B3').value = {formula: 'SUM(C3:C4)+SUM(C$1:C3)+S!C4+Other!C4+F4+LOG10(1)'};
        ws.getCell('B4').value = {formula: 'C3&"C3"&SUM(C2:C4)&SUM(C3:C3)'};
        ws.getCell('F3').value = {formula: 'E3'};
      });
      sheet.getCell('C4').note = 'note';
      table.removeRows(0);
      table.commit();
      expect(sheet.getCell('B3').formula).to.equal('#REF!&"C3"&SUM(C2:C3)&SUM(#REF!)');
      expect(sheet.getCell('C3').note).to.equal('note');
      expect(sheet.getCell('C4').note).to.equal(undefined);
      expect(sheet.getCell('D3').formula).to.equal('C3*2');
      // formulas out of the table stay
      expect(sheet.getCell('E3').formula).to.equal('D3*2');
      expect(sheet.getCell('E4').formula).to.equal('D4*2');
      table.addRow([{formula: 'C3'}, 1], 0);
      table.commit();
      expect(sheet.getCell('B3').formula).to.equal('C3');
      const [again] = (await load(await workbook.xlsx.writeBuffer())).worksheets;
      expect(again.getCell('E4').formula).to.equal('D4*2');
    });

    it('moves the addresses with the name of its sheet, and of no other', async () => {
      const {sheet, table} = await loaded(ws => {
        ws.getCell('B3').value = {formula: "SUM(S!C3:C4)+'S'!$C$4+Other!C3:C4+'it''s'!C3+[1]S!C3+SUM(C1:C3)"};
      });
      table.addRow(['z', 5], 0);
      table.commit();
      expect(sheet.getCell('B4').formula).to.equal(
        "SUM(S!C4:C5)+'S'!$C$5+Other!C3:C4+'it''s'!C3+[1]S!C3+SUM(C1:C4)"
      );
    });

    it('knows its sheet by a name with quotes', async () => {
      const moved = async name => {
        const {sheet, table} = await loaded(ws => {
          ws.name = name;
          ws.getCell('B3').value = {formula: "SUM('it''s'!C3:C4)+'a''''b'!C3"};
        });
        table.addRow(['z', 5], 0);
        table.commit();
        return sheet.getCell('B4').formula;
      };
      expect(await moved("it's")).to.equal("SUM('it''s'!C4:C5)+'a''''b'!C3");
      expect(await moved("a''b")).to.equal("SUM('it''s'!C3:C4)+'a''''b'!C4");
      expect(await moved('b')).to.equal("SUM('it''s'!C3:C4)+'a''''b'!C3");
      // upper and lower case are the same
      expect(await moved("IT'S")).to.equal("SUM('it''s'!C4:C5)+'a''''b'!C3");
    });

    it('takes a copy of a row, rows in another order, and all the rows', async () => {
      const {sheet, table} = await loaded();
      table.addRow([...table.rows[1]]);
      table.rows.reverse();
      table.commit();
      expect(valuesOf(sheet, 3, 5)).to.deep.equal([
        ['y', '2', 'C3*2+$B$1'],
        ['y', '2', 'C4*2+$B$1'],
        ['x', '1', 'C5*2+$B$1'],
      ]);
      // a range does not turn round with its rows
      table.rows[0][2] = {formula: 'SUM(C3:C5)'};
      table.commit();
      table.rows.reverse();
      table.commit();
      expect(sheet.getCell('D5').formula).to.equal('SUM(C3:C5)');
      table.rows = [['a', 1, 2]];
      table.commit();
      expect(valuesOf(sheet, 3, 5)).to.deep.equal([
        ['a', '1', '2'],
        ['Sum', 'SUBTOTAL(109,Sales[n])', null],
        [null, null, null],
      ]);
      expect(sheet.getCell('C3').numFmt).to.equal('0.00');
    });

    it('moves an array formula', async () => {
      const {sheet, table} = await loaded(ws => ws.fillFormula('B4:B4', 'SUM(C3:C4*2)', [6], 'array'));
      table.addRow(['z', 5], 0);
      table.commit();
      expect(sheet.getCell('B5').value).to.deep.equal({
        shareType: 'array',
        ref: 'B5:B5',
        formula: 'SUM(C4:C5*2)',
        result: 6,
      });
    });

    it('does not go over another table', async () => {
      const {sheet, table} = await loaded(ws =>
        ws.addTable({name: 'Next', ref: 'C7', columns: [{name: 'k'}], rows: [[1]]})
      );
      table.addRow(['z', 5]);
      table.commit();
      table.addRow(['w', 6]);
      expect(() => table.commit()).to.throw('There is no space for the table Sales: the table Next is there');
      expect(sheet.getCell('C7').value).to.equal('k');
      expect(table.table.tableRef).to.equal('B2:D6');
    });

    it('takes a style, a filter and a total that the file does not have', async () => {
      const buffer = await file(COLUMNS);
      const workbook = await load(buffer);
      const [sheet] = workbook.worksheets;
      const table = sheet.getTable('Sales');
      expect(table.theme).to.equal(undefined);
      table.theme = 'TableStyleLight1';
      table.getColumn(0).filterButton = true;
      table.getColumn(1).style = {font: {bold: true}};
      table.totalsRow = true;
      table.commit();
      expect(sheet.getCell('C4').font).to.deep.equal({bold: true});
      expect(sheet.getCell('B4').font).to.equal(undefined);
      expect(sheet.getCell('B5').value).to.equal('Total');
      const xml = await tableOf(workbook);
      expect(xml).to.contain('<tableStyleInfo name="TableStyleLight1"');
      expect(xml).to.contain('<autoFilter ref="B2:C4">');
      expect(attribute(xml, 'ref')).to.equal('B2:C5');
    });

    it('is written without a copy if nobody has looked at it, and takes a change after that', async () => {
      const seen = await loaded();
      expect(seen.table.rows.length).to.equal(2);
      const {workbook, sheet, table} = await loaded();
      const xml = await tableOf(workbook);
      expect(xml).to.equal(await tableOf(seen.workbook));
      if (require('../../lib/engine').engine) expect(table._table).to.equal(undefined);

      // the model of the sheet has the rows, and another sheet gets a table of its own
      expect(sheet.model.tables[0].rows.length).to.equal(2);
      const other = new ExcelJS.Workbook();
      other.addWorksheet('T').model = {...sheet.model, name: 'T'};
      table.name = 'Other';
      table.addRow(['z', 3]);
      table.commit();
      expect(attribute(await tableOf(workbook), 'ref')).to.equal('B2:D6');
      expect(await tableOf(other)).to.equal(xml);
    });

    it('changes nothing when there is nothing new', async () => {
      const {workbook, sheet, table} = await loaded();
      const before = await xmlOf(workbook, SHEET);
      const xml = await tableOf(workbook);
      expect(table.rows.length).to.equal(2);
      table.commit();
      table.cacheState();
      table.commit();
      expect(await xmlOf(workbook, SHEET)).to.equal(before);
      expect(await tableOf(workbook)).to.equal(xml);
      expect(sheet.getCell('D4').value.sharedFormula).to.equal('D3');
    });

    it('takes no time with many rows, or with a formula made to be slow', async () => {
      const {workbook} = book({rows: Array.from({length: 20000}, (_, i) => [`x${i}`, {formula: `B${i + 3}&"x"`, result: 'x'}])});
      const [sheet] = (await load(await workbook.xlsx.writeBuffer())).worksheets;
      ['[', '"', "'", 'A1:', 'A1!', '#REF!', '$A$'].forEach((text, i) => {
        sheet.getCell(3 + i, 2).value = {formula: `B3+${text.repeat(100000 / text.length)}`};
      });
      const start = Date.now();
      const table = sheet.getTable('Sales');
      table.removeRows(5000, 100);
      table.addRow(['new', 1], 10);
      table.commit();
      expect(sheet.getCell('C19901').formula).to.equal('B19901&"x"');
      // a busy computer takes longer
      expect(Date.now() - start).to.be.below(15000);
    });

    it('has no limit by accident, and no rows without end', async () => {
      const {table} = await loaded(undefined, xml => xml.replace(/ref="B2:D5"/, 'ref="B2:D1048576"'));
      expect(table.table.tableRef).to.equal('B2:D1048576');
      const names = Array.from({length: 40}, (_, i) => `<tableColumn id="${i + 1}" name="c${i}"/>`).join('');
      const wide = await loaded(undefined, xml =>
        xml.replace(/ref="B2:D5"/, 'ref="B2:AO1048576"').replace(/<tableColumns.*<\/tableColumns>/, `<tableColumns count="40">${names}</tableColumns>`)
      );
      expect(() => wide.table.rows).to.throw('The table Sales has too many cells');
    });
  });
});
