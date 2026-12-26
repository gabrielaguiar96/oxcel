// What a formula says by a name that is gone: a table, a column, a name of cells, or a sheet that another one is now.
// The file says #REF! as Excel does, or there is a warning
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const decode = text =>
  text.replace(/&(apos|quot|lt|gt|amp);/g, (_all, name) => ({apos: '\'', quot: '"', lt: '<', gt: '>', amp: '&'}[name]));
const allOf = (text, pattern) => [...(text || '').matchAll(pattern)].map(([, value]) => decode(value || ''));

const filesOf = async (buffer, id = 1) => {
  const zip = await JSZip.loadAsync(buffer);
  const read = name => (zip.files[name] ? zip.files[name].async('string') : '');
  const sheet = await read(`xl/worksheets/sheet${id}.xml`);
  const book = await read('xl/workbook.xml');
  return {
    formulas: allOf(sheet, /<f(?: [^>]*)?>([^<]*)<\/f>/g),
    // of each cell with a formula: its result, or undefined
    results: [...sheet.matchAll(/<c [^>]*>(?:<f[^>]*\/>|<f.*?<\/f>)(?:<v>([^<]*)<\/v>)?<\/c>/g)].map(([, value]) => value),
    rules: allOf(sheet, /<formula>([^<]*)</g),
    validations: allOf(sheet, /<formula1>([^<]*)</g),
    links: allOf(sheet, /<hyperlink [^>]*location="([^"]*)"/g),
    names: [...book.matchAll(/<definedName ([^>]*)>([^<]*)</g)].map(([, tag, text]) => [
      /name="([^"]*)"/.exec(tag)[1],
      decode(text),
    ]),
  };
};
const written = async workbook => filesOf(await workbook.xlsx.writeBuffer());
const warningsOf = ({warnings}) =>
  warnings.map(({feature, worksheet, count, message}) => [feature, worksheet, count, message.slice(0, 40)]);
const TAKEN = 'Some formulas or names are from before a';
const LATE = 'workbook.moveFormulas was set after some';
const WRITTEN = 'Some formulas or links were written befo';

// the sheet `Out` says the table `Sales` of the sheet `In` in all the ways
const makeSales = formula => {
  const workbook = new ExcelJS.Workbook();
  const [out, data] = ['Out', 'In'].map(name => workbook.addWorksheet(name));
  const table = data.addTable({
    name: 'Sales',
    ref: 'A1',
    columns: ['a', 'b', 'c', 'd'].map(name => ({name})),
    rows: [[1, 2, 3, 4], [5, 6, 7, 8]],
  });
  data.getCell('H9').value = 1;
  out.getCell('A1').value = {formula, result: 8};
  out.getCell('A2').value = {formula, result: 8, shareType: 'shared', ref: 'A2:A3'};
  out.getCell('A3').value = {sharedFormula: 'A2', result: 8};
  out.getCell('A4').value = {formula, result: 8, shareType: 'array', ref: 'A4'};
  out.getCell('B1').value = {formula: 'SUM(Sales[a])', result: 6};
  out.getCell('C1').dataValidation = {type: 'custom', formulae: [formula]};
  out.addConditionalFormatting({ref: 'D1', rules: [{type: 'expression', formulae: [formula], style: {font: {bold: true}}}]});
  workbook.definedNames.setModel([{name: 'total', ranges: [], formula}]);
  return {workbook, out, data, table};
};
const check = async (workbook, formula, other = 'SUM(Sales[a])') => {
  const file = await written(workbook);
  expect(file.formulas).to.deep.equal([formula, other, formula, formula]);
  expect(file.rules).to.deep.equal([formula]);
  expect(file.validations).to.deep.equal([formula]);
  expect(file.names).to.deep.equal([['total', formula]]);
  const isLost = text => (text.includes('#REF!') ? undefined : '8');
  expect(file.results.filter((_, i) => i !== 1)).to.deep.equal([1, 2, 3, 4].map(() => isLost(formula)));
};

describe('A name that is gone', () => {
  [false, true].forEach(moveFormulas => {
    describe(`with moveFormulas = ${moveFormulas}`, () => {
      const make = formula => {
        const all = makeSales(formula);
        all.workbook.moveFormulas = moveFormulas;
        return all;
      };

      it('of a column is #REF! in the file', async () => {
        const changes = [
          ({data}) => data.spliceColumns(2, 1),
          ({table}) => {
            table.removeColumns(1);
            table.commit();
          },
        ];
        for (const change of changes) {
          const all = make('SUM(Sales[b])');
          change(all);
          await check(all.workbook, 'SUM(#REF!)');
          // and again
          await check(all.workbook, 'SUM(#REF!)');
        }
      });

      it('of a table is #REF! in the file', async () => {
        const changes = [
          ({data}) => data.removeTable('Sales'),
          ({data}) => data.spliceColumns(1, 4),
          ({workbook}) => workbook.removeWorksheet('In'),
          ({workbook}) => workbook.getWorksheet('In').destroy(),
        ];
        for (const change of changes) {
          const all = make('SUM(Sales[b])');
          change(all);
          await check(all.workbook, 'SUM(#REF!)', 'SUM(#REF!)');
        }
      });

      it('is not in a range of columns that gets smaller, also if they go one after the other', async () => {
        const {workbook, data} = make('SUM(Sales[[b]:[d]])');
        data.spliceColumns(4, 1);
        data.spliceColumns(2, 1);
        const {formulas, results} = await written(workbook);
        expect(formulas[0]).to.equal('SUM(Sales[[c]:[c]])');
        expect(results[0]).to.equal(undefined);
      });

      it('is the one of the new column or table, if there is one', async () => {
        const columns = ['b', 'a'].map(name => ({name}));
        const changes = [
          ({data}) => {
            data.removeTable('Sales');
            data.addTable({name: 'Sales', ref: 'A1', columns, rows: [[1, 2]]});
          },
          ({data}) => data.addTable({name: 'Sales', ref: 'A1', columns, rows: [[1, 2]]}),
          ({workbook}) => {
            workbook.removeWorksheet('In');
            workbook.addWorksheet('New').addTable({name: 'sales', ref: 'A1', columns, rows: [[1, 2]]});
          },
          ({table}) => {
            table.removeColumns(1);
            table.addColumn({name: 'B'}, [1, 2]);
            table.commit();
          },
        ];
        for (const change of changes) {
          const all = make('SUM(Sales[b])');
          change(all);
          await check(all.workbook, 'SUM(Sales[b])');
        }
        // the new one has no column c
        const all = make('SUM(Sales[c])');
        changes[0](all);
        await check(all.workbook, 'SUM(#REF!)');
      });

      it('of cells stays in the file, and says #REF!', async () => {
        const workbook = new ExcelJS.Workbook();
        workbook.moveFormulas = moveFormulas;
        const [out, data] = ['Out', 'In'].map(name => workbook.addWorksheet(name));
        [1, 2, 3, 4].forEach(row => (data.getRow(row).values = [row, row]));
        out.getCell('A1').value = {formula: 'one+all+own', result: 9};
        const {definedNames} = workbook;
        definedNames.add('In!$A$2', 'one');
        definedNames.add('In!$A$1:$A$4', 'all');
        definedNames.add('In!$B$2', 'removed');
        definedNames.remove('In!$B$2', 'removed');
        data.spliceRows(2, 1);
        const file = await written(workbook);
        expect(file.names).to.deep.equal([
          ['all', 'In!$A$1:$A$3'],
          ['one', '#REF!'],
        ]);
        expect(file.formulas).to.deep.equal(['one+all+own']);
        // the list of the user has only what is there
        expect(definedNames.model.map(({name}) => name)).to.deep.equal(['all']);
        // it is a name of a file like the others
        const again = new ExcelJS.Workbook();
        await again.xlsx.load(await workbook.xlsx.writeBuffer());
        expect((await written(again)).names).to.deep.equal([
          ['all', 'In!$A$1:$A$3'],
          ['one', '#REF!'],
        ]);
        // and it can get cells again
        data.getCell('B1').name = 'one';
        expect((await written(workbook)).names).to.deep.equal([
          ['one', 'In!$B$1'],
          ['all', 'In!$A$1:$A$3'],
        ]);
      });
    });
  });

  it('of a table can look like a column, and the cells stay', async () => {
    const workbook = new ExcelJS.Workbook();
    const [out, data] = ['Out', 'In'].map(name => workbook.addWorksheet(name));
    data.addTable({name: 'T', ref: 'A1', columns: [{name: 'a'}], rows: [[1]]});
    data.getCell('T2').name = 'cell';
    out.getCell('A1').value = {formula: 'SUM($T$1,T:T,$T:$T,In!$T$2,T$1,$T1)', result: 1};
    out.getCell('A2').value = {formula: 'SUM(T[a])+SUM(T)', result: 1};
    data.removeTable('T');
    const {formulas, results, names} = await written(workbook);
    expect(formulas).to.deep.equal(['SUM($T$1,T:T,$T:$T,In!$T$2,T$1,$T1)', 'SUM(#REF!)+SUM(#REF!)']);
    expect(results).to.deep.equal(['1', undefined]);
    expect(names).to.deep.equal([['cell', 'In!$T$2']]);
  });

  it('is only in the file, and a copy of the workbook knows it', async () => {
    const {workbook, out, data} = makeSales('SUM(Sales[b])');
    data.spliceColumns(2, 1);
    expect(out.getCell('A1').value).to.deep.equal({formula: 'SUM(Sales[b])', result: 8});
    const copy = new ExcelJS.Workbook();
    const {model} = workbook;
    expect(JSON.parse(JSON.stringify(model.lostTables))).to.deep.equal(model.lostTables);
    copy.model = model;
    await check(copy, 'SUM(#REF!)');
  });

  it('of a table with a new name is no loss', async () => {
    const {workbook, table} = makeSales('SUM(Sales[b])');
    table.removeColumns(2);
    table.name = 'Other';
    table.commit();
    await check(workbook, 'SUM(Sales[b])');
  });

  it('is not there twice, also as the name of a table', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('In');
    sheet.getCell('A5').value = 1;
    ['one', 'two'].forEach(name => workbook.definedNames.add('In!$A$2', name));
    sheet.spliceRows(2, 1);
    workbook.definedNames.add('In!$A$1', 'ONE');
    sheet.addTable({name: 'Two', ref: 'C1', columns: [{name: 'a'}], rows: [[1]]});
    expect((await written(workbook)).names).to.deep.equal([['ONE', 'In!$A$1']]);
  });

  it('of a sheet takes the old result away with moveFormulas too', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.moveFormulas = true;
    const [out, , feb] = ['Out', 'Jan', 'Feb'].map(name => workbook.addWorksheet(name));
    const formula = 'Jan!A1+Feb!A1';
    out.getCell('A1').value = {formula, result: 1};
    out.getCell('A2').value = {formula, result: 1, shareType: 'shared', ref: 'A2:A3'};
    out.getCell('A3').value = {sharedFormula: 'A2', result: 1};
    out.getCell('A4').value = {formula: 'Feb!A1', result: 1};
    workbook.removeWorksheet('Jan');
    feb.name = 'Jan';
    const {formulas, results} = await written(workbook);
    expect(formulas).to.deep.equal(['#REF!+Jan!A1', '#REF!+Jan!A1', 'Jan!A1']);
    expect(results).to.deep.equal([undefined, undefined, undefined, '1']);
  });
});

describe('A warning says that a formula can be about another sheet', () => {
  const make = names => {
    const workbook = new ExcelJS.Workbook();
    const sheets = names.map(name => workbook.addWorksheet(name));
    return {workbook, sheets};
  };

  [false, true].forEach(moveFormulas => {
    it(`if a sheet gets the name of one that is gone, with moveFormulas = ${moveFormulas}`, async () => {
      const {workbook, sheets: [out, data, other]} = make(['Out', 'It\'s', 'Other']);
      workbook.moveFormulas = moveFormulas;
      out.getCell('A1').value = {formula: '\'It\'\'s\'!A1', result: 1};
      out.getCell('A2').value = {formula: 'SUM(\'it\'\'s\'!A1,1)', result: 1};
      out.getCell('A3').value = {formula: 'Other!A1', result: 1};
      out.getCell('B1').dataValidation = {type: 'custom', formulae: ['\'It\'\'s\'!A1>1']};
      workbook.definedNames.add('\'It\'\'s\'!$A$1', 'cell');
      workbook.removeWorksheet(data.id);
      expect(workbook.warnings).to.deep.equal([]);
      if (!moveFormulas) {
        // the same formulas are not counted again
        workbook.addWorksheet('It\'s');
        workbook.removeWorksheet('It\'s');
      }
      if (moveFormulas) other.name = 'It\'s';
      else workbook.addWorksheet('It\'s');
      expect(warningsOf(workbook)).to.deep.equal([['formulas', 'It\'s', 4, TAKEN]]);
      // the user has written this one after that
      out.getCell('A4').value = {formula: '\'It\'\'s\'!A1', result: 1};
      await written(workbook);
      await written(workbook);
      expect(warningsOf(workbook)).to.deep.equal([['formulas', 'It\'s', 4, TAKEN]]);
    });
  });

  it('but not if all the formulas are newer, or know both sheets', async () => {
    const {workbook, sheets: [out, , feb]} = make(['Out', 'Jan', 'Feb']);
    out.getCell('A1').value = {formula: 'Jan!A1+Feb!A1', result: 1};
    workbook.removeWorksheet('Jan');
    feb.name = 'Jan';
    out.getCell('A2').value = {formula: 'Jan!A1', result: 1};
    const {formulas} = await written(workbook);
    expect(formulas).to.deep.equal(['#REF!+Jan!A1', 'Jan!A1']);
    expect(workbook.warnings).to.deep.equal([]);
  });

  it('and does not change the rows of a table for that', async () => {
    const {workbook, sheets: [out]} = make(['Out', 'Jan']);
    const table = out.addTable({name: 'T', ref: 'A1', columns: [{name: 'a'}], rows: [[{formula: 'Jan!A1', result: 1}]]});
    out.getCell('A2').value = {formula: 'Jan!A2', result: 1};
    workbook.removeWorksheet('Jan');
    workbook.addWorksheet('Jan');
    expect(workbook.warnings.length).to.equal(1);
    table.headerRow = true;
    expect(table.table.rows[0][0].formula).to.equal('Jan!A1');
  });

  it('if moveFormulas comes after a change of names', async () => {
    const {workbook, sheets: [out, jan, feb, other]} = make(['Out', 'Jan', 'Feb', 'Other']);
    out.getCell('A1').value = {formula: 'Feb!A1', result: 1};
    out.getCell('A2').value = {formula: 'Other!A1', result: 1};
    workbook.definedNames.add('Feb!$A$1', 'cell');
    feb.name = 'Mar';
    jan.name = 'Feb';
    workbook.moveFormulas = true;
    other.name = 'New';
    expect(warningsOf(workbook)).to.deep.equal([['formulas', undefined, 2, LATE]]);
    expect((await written(workbook)).formulas).to.deep.equal(['Feb!A1', 'New!A1']);
    expect(warningsOf(workbook)).to.deep.equal([['formulas', undefined, 2, LATE]]);
  });

  it('but not if moveFormulas was there from the first one', async () => {
    const {workbook, sheets: [out, jan, feb]} = make(['Out', 'Jan', 'Feb']);
    workbook.moveFormulas = true;
    out.getCell('A1').value = {formula: 'Feb!A1', result: 1};
    feb.name = 'Mar';
    jan.name = 'Feb';
    jan.name = 'Jan';
    expect((await written(workbook)).formulas).to.deep.equal(['Mar!A1']);
    expect(workbook.warnings).to.deep.equal([]);
  });

  const stream = async (options, use) => {
    const chunks = [];
    const output = new (require('stream').Writable)({
      write(chunk, _encoding, next) {
        chunks.push(chunk);
        next();
      },
    });
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream: output, ...options});
    use(workbook);
    await workbook.commit();
    return {workbook, file: await filesOf(Buffer.concat(chunks))};
  };

  it('if a stream has written a formula before a sheet gets another name', async () => {
    const {workbook, file} = await stream({}, writer => {
      const [out, jan, feb] = ['Out', 'Jan', 'It\'s'].map(name => writer.addWorksheet(name));
      out.addRow([{formula: 'Jan!A1+Jan!A2', result: 1}]).commit();
      out.addRow([{formula: 'SUM(Jan:\'It\'\'s\'!A1)+\'It\'\'s\'!A1', result: 1}]).commit();
      out.addRow([{formula: 'SUM(\'Jan:It\'\'s\'!A1)', result: 'a'}]).commit();
      out.addRow([{formula: 'Jan!A1', result: {error: '#N/A'}}]).commit();
      out.addRow([{formula: 'Out!A1&"Jan!"', result: 1}]).commit();
      out.addRow([{formula: '[1]Jan!A1+\'[1]Jan\'!A1', result: 1}]).commit();
      jan.name = 'New';
      feb.name = 'Feb';
      out.addRow([{formula: 'Jan!A1', result: 1}]).commit();
      out.addRow([{formula: 'New!A1', result: 1}]).commit();
    });
    expect(file.formulas[0]).to.equal('Jan!A1+Jan!A2');
    expect(file.formulas.slice(-2)).to.deep.equal(['New!A1', 'New!A1']);
    expect(warningsOf(workbook)).to.deep.equal([
      ['formulas', 'New', 1, WRITTEN],
      ['formulas', 'Feb', 1, WRITTEN],
    ]);
  });

  it('if a stream has written the rules and links of a sheet before that', async () => {
    const {workbook, file} = await stream({}, writer => {
      const [out, jan, two] = ['Out', 'Jan', 'In 2'].map(name => writer.addWorksheet(name));
      out.getCell('A1').value = {text: 'go', hyperlink: '#Jan!A1'};
      out.getCell('A2').value = {text: 'go', hyperlink: '#In 2!A1'};
      const rule = {type: 'custom', formulae: ['Jan!A1>1']};
      ['A1', 'A2', 'A3'].forEach(address => (out.getCell(address).dataValidation = rule));
      out.addConditionalFormatting({ref: 'A1', rules: [{type: 'expression', formulae: ['Jan!A1>2'], style: {}}]});
      out.commit();
      jan.name = 'New';
      two.name = 'Two';
    });
    expect(file.links.length).to.equal(2);
    expect(file.validations[0]).to.equal('Jan!A1>1');
    expect(file.rules).to.deep.equal(['Jan!A1>2']);
    expect(warningsOf(workbook)).to.deep.equal([
      ['formulas', 'New', 1, WRITTEN],
      ['formulas', 'Two', 1, WRITTEN],
    ]);
  });

  it('for each of these alone, and not for a link to a page', async () => {
    const formula = 'Jan!A1>1';
    const style = {};
    const uses = {
      formula: out => (out.getCell('A1').value = {formula, result: 1}),
      link: out => (out.getCell('A1').value = {text: 'go', hyperlink: '#Jan!A1'}),
      validation: out => (out.getCell('A1').dataValidation = {type: 'custom', formulae: [formula]}),
      rule: out => out.addConditionalFormatting({ref: 'A1', rules: [{type: 'expression', formulae: [formula], style}]}),
      limit: out => {
        const cfvo = [{type: 'min'}, {type: 'formula', value: 'Jan!A1'}];
        const color = [{argb: 'FF000000'}, {argb: 'FFFFFFFF'}];
        out.addConditionalFormatting({ref: 'A1', rules: [{type: 'colorScale', cfvo, color}]});
      },
      page: out => (out.getCell('A1').value = {text: 'go', hyperlink: 'https://example.com/#!/a'}),
    };
    const found = {};
    for (const useStyles of [true, false]) {
      for (const [name, use] of Object.entries(uses)) {
        const {workbook} = await stream({useStyles}, writer => {
          const [out, jan] = ['Out', 'Jan'].map(sheet => writer.addWorksheet(sheet));
          use(out);
          out.commit();
          jan.name = 'New';
        });
        found[name] = warningsOf(workbook).length;
      }
      expect(found).to.deep.equal({formula: 1, link: 1, validation: 1, rule: 1, limit: 1, page: 0});
    }
  });

  it('but not if no formula is about a sheet', async () => {
    const {workbook} = await stream({}, writer => {
      const [out, jan] = ['Out', 'Jan'].map(name => writer.addWorksheet(name));
      out.addRow([{formula: 'A2+1', result: 1}, 'Jan!A1']).commit();
      jan.name = 'New';
      out.addRow([{formula: 'New!A1', result: 1}]).commit();
    });
    expect(workbook.warnings).to.deep.equal([]);
  });

  it('but not if the sheet has its old name in the end', async () => {
    const {workbook} = await stream({useStyles: true, useSharedStrings: true}, writer => {
      const [out, jan, feb] = ['Out', 'Jan', 'Feb'].map(name => writer.addWorksheet(name));
      out.addRow([{formula: 'Jan!A1', result: 1}]).commit();
      jan.name = 'New';
      feb.name = 'Mar';
      jan.name = 'Jan';
      feb.name = 'Feb';
      out.addRow([{formula: 'Feb!A1', result: 1}]).commit();
    });
    expect(workbook.warnings).to.deep.equal([]);
  });

  it('and if a stream has written one with a name that the sheet had for some time', async () => {
    const {workbook} = await stream({}, writer => {
      const [out, jan, feb] = ['Out', 'Jan', 'Feb'].map(name => writer.addWorksheet(name));
      feb.name = 'Mar';
      jan.name = 'New';
      out.addRow([{formula: 'New!A1', result: 1}]).commit();
      jan.name = 'Jan';
      feb.name = 'MAR';
    });
    expect(warningsOf(workbook)).to.deep.equal([['formulas', 'Jan', 1, WRITTEN]]);
  });
});
