// Sheets, styles and tables go to their xforms while they are read. What the fast parser does not know goes to saxes,
// and one part must not have what another one had.
const {load, patch, partOf, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');
const {feed} = verquire('utils/fast-sax');

const STYLES = 'xl/styles.xml';
const TABLE = i => `xl/tables/table${i}.xml`;

const book = () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S');
  sheet.addRows([[1, {text: 'x', hyperlink: 'http://a.b'}], [2], [3]]);
  sheet.mergeCells('A5:B6');
  sheet.getColumn(3).width = 30;
  sheet.getRow(2).addPageBreak();
  const styles = [{font: {bold: true}}, {font: {bold: true}}, {fill: {type: 'pattern', pattern: 'solid', bgColor: {argb: 'FFFF0000'}}}];
  styles.forEach((style, i) => {
    sheet.addConditionalFormatting({ref: `A${i + 1}`, rules: [{type: 'expression', formulae: [`A${i + 1}<5`], style}]});
  });
  sheet.getCell('A1').dataValidation = {type: 'whole', operator: 'between', formulae: [1, 5], allowBlank: true};
  sheet.getCell('A2').dataValidation = {type: 'list', formulae: ['"a,b"'], allowBlank: true};
  sheet.getCell('A3').dataValidation = {type: 'custom', formulae: ['A3>B3'], allowBlank: true};
  return workbook;
};

describe('a part that an xform reads at once', () => {
  const look = ({model}) => {
    const [{conditionalFormattings, dataValidations, merges, rowBreaks, cols, rows}] = model.worksheets;
    return JSON.parse(JSON.stringify({conditionalFormattings, dataValidations, merges, rowBreaks, cols, rows}));
  };

  it('is the same if saxes has to read it', async () => {
    const buffer = await book().xlsx.writeBuffer();
    const usual = await load(buffer);
    const comment = xml => xml.replace(/(<\/(?:worksheet|styleSheet)>)/, '<!-- end -->$1');
    const other = await load(await patch(buffer, {[SHEET]: comment, [STYLES]: comment}));
    expect(look(other)).to.deep.equal(look(usual));
    expect(look(usual).conditionalFormattings.map(({rules: [{style}]}) => style.font || style.fill.pattern)).to.deep.equal([
      {bold: true},
      {bold: true},
      'solid',
    ]);
    expect(other.warnings).to.deep.equal(usual.warnings);
    expect(await partOf(other, SHEET)).to.equal(await partOf(usual, SHEET));
    expect(await partOf(other, STYLES)).to.equal(await partOf(usual, STYLES));
  });

  it('has a limit for its validations that does not count twice', async () => {
    const rule = '<dataValidations count="2"><dataValidation type="list" sqref="C1:C150000"><formula1>"a"</formula1></dataValidation><dataValidation type="list" sqref="D1:D9"><formula1>"b"</formula1></dataValidation></dataValidations>';
    const buffer = await patch(await book().xlsx.writeBuffer(), {
      [SHEET]: xml => xml.replace(/<dataValidations.*<\/dataValidations>/, rule).replace('</worksheet>', '<!-- end --></worksheet>'),
    });
    const [sheet] = (await load(buffer)).worksheets;
    expect(Object.keys(sheet.dataValidations.model)).to.have.length(150009);
  });

  it('is an error if it is another thing, or ends too early', async () => {
    const buffer = await book().xlsx.writeBuffer();
    const outcome = changes => patch(buffer, changes).then(load).then(
      ({warnings = []}) => warnings.map(({message}) => message).join(),
      ({message}) => message
    );
    expect(await outcome({[SHEET]: '<other xmlns="x"/>'})).to.match(/sheet1.xml has something else in it/);
    expect(await outcome({[SHEET]: xml => xml.slice(0, -40)})).to.match(/sheet1.xml/);
    expect(await outcome({[STYLES]: '<other xmlns="x"/>'})).to.match(/styles.xml has something else in it/);
    expect(await outcome({[STYLES]: ' '})).to.match(/styles.xml is empty/);
  });

  it('gives what is not in the models a place, but not what is', () => {
    const text = '<a><b x="1"><c y="2"/></b><rule z="3"><c y="4"/></rule><b x="5"/></a>';
    const xform = {parseOpen() {}, parseText() {}, parseClose: () => true};
    const {index} = feed(text, new Set(['rule']), xform, new Set(['rule']));
    expect(index.names).to.deep.equal(['a', 'b', 'c', 'rule', 'b']);
    expect(index.nodes.map(node => node && node.attributes)).to.deep.equal([{}, {x: '1'}, {y: '2'}, undefined, {x: '5'}]);
    expect(index.next).to.deep.equal([5, 3, 3, 4, 5]);
  });
});

describe('the tables of a file', () => {
  const file = () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('S');
    ['A1', 'D1', 'G1', 'J1'].forEach((ref, i) => {
      sheet.addTable({name: `Sales${i + 1}`, ref, headerRow: true, columns: [{name: 'a', filterButton: true}, {name: 'b'}], rows: [[1, 2], [3, 4]]});
    });
    return workbook.xlsx.writeBuffer();
  };
  const FILTERED = '<filterColumn colId="0"><customFilters and="1"><customFilter operator="greaterThan" val="1"/></customFilters></filterColumn>';
  const changes = {
    [TABLE(1)]: xml => xml.replace(/<filterColumn colId="0"[^>]*>/, FILTERED),
    [TABLE(2)]: xml => xml.replace(/<autoFilter.*<\/autoFilter>/, '').replace(/<tableStyleInfo[^>]*>/, ''),
  };

  it('have nothing of the one before', async () => {
    const sheet = (await load(await patch(await file(), changes))).getWorksheet('S');
    const [first, second, third] = ['Sales1', 'Sales2', 'Sales3'].map(name => sheet.getTable(name).table);
    expect(first.columns[0].customFilters).to.have.length(1);
    expect(second.autoFilterRef).to.equal(undefined);
    expect(second.style).to.equal(undefined);
    expect(second.columns.map(({name, customFilters}) => [name, customFilters])).to.deep.equal([['a', undefined], ['b', undefined]]);
    expect(third.autoFilterRef).to.equal('G1:H3');
    expect(third.columns[0].customFilters).to.equal(undefined);
    expect(third.style.theme).to.equal('TableStyleMedium2');
  });

  it('are there after one that is broken', async () => {
    const workbook = await load(await patch(await file(), {...changes, [TABLE(2)]: xml => xml.replace('</tableColumns>', '')}));
    const sheet = workbook.getWorksheet('S');
    expect(workbook.warnings.map(({message}) => message).join()).to.match(/table2.xml/);
    expect(sheet.getTables().map(({name}) => name)).to.deep.equal(['Sales1', 'Sales3', 'Sales4']);
    expect(sheet.getTable('Sales3').table.columns.map(({name}) => name)).to.deep.equal(['a', 'b']);
    expect(sheet.getTable('Sales3').table.columns[0].customFilters).to.equal(undefined);
  });

  it('are the same if nobody has looked at them, or if somebody has', async () => {
    const buffer = await patch(await file(), changes);
    const [untouched, looked] = [await load(buffer), await load(buffer)];
    looked.getWorksheet('S').getTables().forEach(table => expect(table.rows || table.table.rows).to.have.length(2));
    for (const i of [1, 2, 3, 4]) expect(await partOf(untouched, TABLE(i))).to.equal(await partOf(looked, TABLE(i)));
    // a copy takes them before they change
    const copy = untouched.addWorksheet('copy');
    copy.model = {...untouched.getWorksheet('S').model, name: 'copy', tables: []};
    untouched.getWorksheet('S').insertRow(1, []);
    expect(untouched.getWorksheet('S').getTable('Sales3').table.tableRef).to.equal('G2:H4');
  });
});

describe('the validation of one cell of a file', () => {
  it('moves its formula to another cell if it is relative', async () => {
    const workbook = await load(await book().xlsx.writeBuffer());
    const sheet = workbook.getWorksheet('S');
    ['A1', 'A2', 'A3'].forEach((address, i) => {
      sheet.getCell(`D${i + 11}`).dataValidation = sheet.getCell(address).dataValidation;
    });
    const xml = await partOf(workbook, SHEET);
    const formulaOf = address => (new RegExp(`sqref="${address}"[^>]*>(.*?)</dataValidation>`).exec(xml) || [])[1];
    expect(formulaOf('D11')).to.equal('<formula1>1</formula1><formula2>5</formula2>');
    expect(formulaOf('D12')).to.match(/<formula1>(?:"|&quot;)a,b(?:"|&quot;)<\/formula1>/);
    expect(formulaOf('D13')).to.equal('<formula1>D13&gt;E13</formula1>');
  });
});
