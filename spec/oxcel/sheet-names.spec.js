// What names a sheet goes with it when the sheet gets another name, and says #REF! when it is gone: formulas, names,
// rules, the formulas of tables, and links. Without `workbook.moveFormulas` that is only in the file
const v8 = require('v8');
const JSZip = require('jszip');
const {loadAll, write, replace} = require('./kept');
const {anchor, shape} = require('./package');

const ExcelJS = verquire('exceljs');
const {SheetNames} = verquire('doc/former-names');

const decode = text =>
  text.replace(/&(apos|quot|lt|gt|amp);/g, (_all, name) => ({apos: '\'', quot: '"', lt: '<', gt: '>', amp: '&'}[name]));
const allOf = (text, pattern) => [...(text || '').matchAll(pattern)].map(([, value]) => decode(value));

// a workbook that names the sheet `Old` in all the ways, from the sheet `Other`
const make = (old = 'Old', text = old) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet(old);
  const other = workbook.addWorksheet('Other');
  for (let row = 1; row <= 5; row++) sheet.getRow(row).values = [row, row * 2, {formula: `A${row}+1`, result: row + 1}];
  sheet.getCell('A2').name = 'cell';
  workbook.definedNames.add(`${text}!$A$1:$B$3`, 'range');
  workbook.definedNames.setModel([
    ...workbook.definedNames.model,
    {name: 'calc', ranges: [], formula: `OFFSET(${text}!$A$1,1,0)`},
  ]);
  other.getCell('A1').value = {formula: `${text}!$A$4*2`, result: 8};
  other.getCell('A2').value = {formula: `SUM(${text}!$A$1:$A$4)`, result: 10, shareType: 'array', ref: 'A2:A2'};
  other.getCell('B1').value = {formula: `${text}!A4`, result: 4, shareType: 'shared', ref: 'B1:B2'};
  other.getCell('B2').value = {sharedFormula: 'B1', result: 5};
  other.getCell('C1').value = {text: 'go', hyperlink: `#${text}!A4`};
  other.getCell('D1').dataValidation = {type: 'list', formulae: [`${text}!$A$1:$A$4`]};
  other.addConditionalFormatting({
    ref: 'E1:E3',
    rules: [
      {type: 'expression', priority: 1, formulae: [`${text}!$A$4>1`], style: {font: {bold: true}}},
      {type: 'colorScale', priority: 2, cfvo: [{type: 'min'}, {type: 'formula', value: `${text}!$A$4`}], color: [{argb: 'FFFFFFFF'}, {argb: 'FF00FF00'}]},
    ],
  });
  other.addTable({
    name: 'T',
    ref: 'G1',
    totalsRow: true,
    columns: [{name: 'a'}, {name: 'b', totalsRowFunction: 'custom', totalsRowFormula: `SUM(${text}!$A$1:$A$4)`}],
    rows: [[1, 2]],
  });
  return {workbook, sheet, other};
};

const formulasOf = (xml, tag = 'f') => allOf(xml, new RegExp(`<${tag}(?: [^>]*)?>([^<]*)<`, 'g'));

const texts = async (workbook, options) => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer(options));
  const read = async name => (zip.files[name] ? zip.files[name].async('string') : '');
  const [book, table] = [await read('xl/workbook.xml'), await read('xl/tables/table1.xml')];
  const names = allOf(book, /<sheet [^>]*?name="([^"]*)"/g);
  const xml = await read(`xl/worksheets/sheet${workbook.getWorksheet('Other').id}.xml`);
  const byName = {};
  [...book.matchAll(/<definedName [^>]*?name="([^"]*)"[^>]*>([^<]*)/g)].forEach(([, name, text]) => {
    byName[name] = decode(text);
  });
  return {
    names,
    byName,
    // the other cells of a shared formula have no text
    cells: formulasOf(xml).filter(Boolean),
    links: allOf(xml, /<hyperlink [^>]*?location="([^"]*)"/g),
    rules: formulasOf(xml, 'formula').concat(allOf(xml, /<cfvo type="formula" val="([^"]*)"/g)),
    validations: formulasOf(xml, 'formula1'),
    table: formulasOf(table, 'totalsRowFormula'),
    xml,
  };
};

// what the file has if the formulas say `name`, and row 4 is now `last`
const expected = (name, last = 4) => ({
  byName: {
    cell: `'${name}'!$A$${last - 2}`,
    range: `'${name}'!$A$${last - 3}:$B$${last - 1}`,
    calc: `OFFSET(${name}!$A$1,1,0)`,
  },
  cells: [`${name}!$A$4*2`, `${name}!A4`, `SUM(${name}!$A$1:$A$4)`, `SUM(${name}!$A$1:$A$4)`],
  links: [`${name}!A4`],
  rules: [`${name}!$A$${last}>1`, `${name}!$A$${last}`],
  validations: [`${name}!$A$${last - 3}:$A$${last}`],
  table: [`SUM(${name}!$A$1:$A$4)`],
});
const withoutQuotes = object => JSON.parse(JSON.stringify(object).replace(/'(\w+)'!/g, '$1!'));
const check = (found, wanted) => {
  const {xml, names, ...rest} = found;
  const sort = one => ({...withoutQuotes(one), cells: [...withoutQuotes(one).cells].sort()});
  expect(sort(rest)).to.deep.equal(sort(wanted));
};
// all that the user can see and that has a formula
const seen = ({workbook, other}) =>
  JSON.stringify([
    workbook.definedNames.model,
    other.conditionalFormattings,
    other.dataValidations.model,
    ['A1', 'A2', 'B1', 'B2', 'C1', 'H3'].map(address => other.getCell(address).value),
    other.getTable('T').table.columns,
  ]);

describe('the name of a sheet in formulas', function() {
  this.timeout(20000);

  [false, true].forEach(moveFormulas =>
    describe(moveFormulas ? 'with moveFormulas' : 'without moveFormulas', () => {
      const start = (...args) => {
        const all = make(...args);
        all.workbook.moveFormulas = moveFormulas;
        return all;
      };

      it('is the new one in the file, also twice and after the file is read again', async () => {
        const all = start();
        check(await texts(all.workbook), expected('Old'));
        const before = seen(all);
        all.sheet.name = 'New';
        if (!moveFormulas) expect(seen(all)).to.equal(before);
        else expect(all.other.getCell('A1').value).to.deep.equal({formula: 'New!$A$4*2', result: 8});
        const after = seen(all);
        const first = await texts(all.workbook);
        check(first, expected('New'));
        expect(first.xml).to.include('<v>8</v>');
        check(await texts(all.workbook), expected('New'));
        expect(seen(all)).to.equal(after);
        all.sheet.name = 'Newer';
        check(await texts(all.workbook), expected('Newer'));

        const again = new ExcelJS.Workbook();
        await again.xlsx.load(await all.workbook.xlsx.writeBuffer());
        check(await texts(again), expected('Newer'));
        again.getWorksheet('Newer').name = 'Last';
        check(await texts(again), expected('Last'));
      });

      it('follows the rows and columns of a sheet with a new name', async () => {
        const all = start();
        all.sheet.name = 'New';
        all.sheet.insertRow(1, ['title']);
        const found = await texts(all.workbook);
        const wanted = expected('New', 5);
        if (moveFormulas) {
          wanted.cells = ['New!$A$5*2', 'New!A5', 'SUM(New!$A$2:$A$5)', 'SUM(New!$A$2:$A$5)'];
          wanted.table = ['SUM(New!$A$2:$A$5)'];
          wanted.byName.calc = 'OFFSET(New!$A$2,1,0)';
        }
        check(found, wanted);
        expect(all.sheet.getCell('A3').names).to.include.members(['cell', 'range']);
        all.sheet.getCell('A3').names = ['own'];
        expect(all.sheet.getCell('A3').names).to.deep.equal(['own']);
      });

      it('stays if the user writes the formulas', async () => {
        const all = start();
        all.sheet.name = 'New';
        all.other.getCell('A1').value = {formula: 'New!$A$4*2', result: 8};
        const {cells} = await texts(all.workbook);
        expect(cells).to.include('New!$A$4*2');
      });

      it('is #REF! if the sheet is gone, and the rest of the formula stays', async () => {
        const all = start();
        all.other.getCell('A3').value = {formula: 'SUM(B1,Old!B1:B3)*2+Old!total', result: 3};
        all.workbook.removeWorksheet(all.sheet.id);
        // the user still sees what it was
        expect(all.other.getCell('A1').formula).to.equal('Old!$A$4*2');
        const found = await texts(all.workbook);
        check(found, {
          byName: {cell: '#REF!', range: '#REF!', calc: 'OFFSET(#REF!,1,0)'},
          cells: ['#REF!*2', '#REF!', 'SUM(#REF!)', 'SUM(#REF!)', 'SUM(B1,#REF!)*2+#REF!'],
          links: ['Old!A4'],
          rules: ['#REF!>1', '#REF!'],
          validations: ['#REF!'],
          table: ['SUM(#REF!)'],
        });
        // Excel finds the results
        const rows = found.xml.slice(0, found.xml.indexOf('<c r="G1"'));
        expect(rows).to.not.include('<v>8</v>').and.not.include('<v>10</v>');
        const again = new ExcelJS.Workbook();
        await again.xlsx.load(await all.workbook.xlsx.writeBuffer());
        expect((await texts(again)).byName.cell).to.equal('#REF!');
      });

      it('means the new sheet if the old one is removed and made again', async () => {
        const all = start();
        all.workbook.removeWorksheet('Old');
        all.workbook.addWorksheet('Old').getCell('A4').value = 4;
        check(await texts(all.workbook), expected('Old'));
      });

      it('has quotes if it needs them, with accents and quotes in it', async () => {
        for (const [name, text] of [['It\'s São João', '\'It\'\'s São João\''], ['A1', '\'A1\''], ['Ação', 'Ação'], ['2026', '\'2026\'']]) {
          const all = start('Old data', '\'Old data\'');
          all.other.getCell('C1').value = {text: 'go', hyperlink: '#Old data!A4'};
          all.sheet.name = name;
          // eslint-disable-next-line no-await-in-loop
          const found = await texts(all.workbook);
          expect(found.cells).to.include.members([`${text}!$A$4*2`, `SUM(${text}!$A$1:$A$4)`]);
          expect(found.links).to.deep.equal([`${text}!A4`]);
          expect(found.validations).to.deep.equal([`${text}!$A$1:$A$4`]);
          expect(found.byName.calc).to.equal(`OFFSET(${text}!$A$1,1,0)`);
          const again = new ExcelJS.Workbook();
          // eslint-disable-next-line no-await-in-loop
          await again.xlsx.load(await all.workbook.xlsx.writeBuffer());
          expect(again.getWorksheet('Other').getCell('A1').formula).to.equal(`${text}!$A$4*2`);
          expect(again.definedNames.getRanges('cell').ranges).to.have.length(1);
        }
      });

      it('goes to another workbook with the model', async () => {
        const all = start();
        all.sheet.name = 'New';
        const copy = new ExcelJS.Workbook();
        copy.model = v8.deserialize(v8.serialize(all.workbook.model));
        check(await texts(copy), expected('New'));
        const other = start();
        other.workbook.removeWorksheet('Old');
        const second = new ExcelJS.Workbook();
        second.model = other.workbook.model;
        expect((await texts(second)).cells).to.include('#REF!*2');
      });
    })
  );

  it('changes only if no other sheet has it', async () => {
    const all = make();
    all.sheet.name = 'Backup';
    all.workbook.addWorksheet('Old').getCell('A4').value = 7;
    check(await texts(all.workbook), expected('Old'));
    all.workbook.getWorksheet('Old').insertRow(1, []);
    // the names of the new sheet move, and not those of the other one
    expect((await texts(all.workbook)).byName.cell).to.match(/^'?Old'?!\$A\$3$/);
    all.workbook.getWorksheet('Backup').insertRow(1, []);
    expect((await texts(all.workbook)).byName.cell).to.match(/^'?Old'?!\$A\$3$/);
  });

  it('of two sheets that change places is right with moveFormulas, and stays without it', async () => {
    for (const moveFormulas of [true, false]) {
      const {workbook, sheet, other} = make();
      workbook.moveFormulas = moveFormulas;
      const second = workbook.addWorksheet('Second');
      other.getCell('A3').value = {formula: 'Second!B2-Old!B2', result: 0};
      sheet.name = 'tmp';
      second.name = 'Old';
      sheet.name = 'Second';
      // eslint-disable-next-line no-await-in-loop
      const {cells, byName} = await texts(workbook);
      expect(cells).to.include(moveFormulas ? 'Old!B2-Second!B2' : 'Second!B2-Old!B2');
      expect(byName.calc).to.equal(`OFFSET(${moveFormulas ? 'Second' : 'Old'}!$A$1,1,0)`);
    }
  });

  it('is found in a formula of any form', () => {
    const names = new SheetNames(
      [{name: 'Old', now: 'New one'}, {name: 'Mar 1', now: 'Mar'}, {name: 'Gone', next: 'D', previous: 'B'}, {name: 'Lost', next: undefined, previous: 'D'}],
      ['A', 'B', 'D', 'New one', 'Mar']
    );
    const cases = {
      'old!A1+OLD!$B:$B': '\'New one\'!A1+\'New one\'!$B:$B',
      '\'Mar 1\'!A1': 'Mar!A1',
      'IF(A1="Old!A1",Old!A1,"it\'s Old!")': 'IF(A1="Old!A1",\'New one\'!A1,"it\'s Old!")',
      '[1]Old!A1+\'[1]Old\'!A1+\'C:\\[b.xlsx]Old\'!A1': '[1]Old!A1+\'[1]Old\'!A1+\'C:\\[b.xlsx]Old\'!A1',
      'Older!A1+Not_Old!A1+Old': 'Older!A1+Not_Old!A1+Old',
      'Sales[Old!x]+#REF!+Old!#REF!': 'Sales[Old!x]+#REF!+\'New one\'!#REF!',
      'SUM(A:Old!B2)': 'SUM(\'A:New one\'!B2)',
      'SUM(\'A:Mar 1\'!B2)': 'SUM(A:Mar!B2)',
      'Old!A1:Old!B2': '\'New one\'!A1:\'New one\'!B2',
      'Gone!A1:Gone!B2+Gone!A1#': '#REF!:#REF!+#REF!',
      'SUM(Gone!1:2,Gone!name)-A!Gone': 'SUM(#REF!,#REF!)-A!Gone',
      // as in Excel, the sheets that are left between the two
      'SUM(A:Gone!B2)+SUM(Gone:D!B2)': 'SUM(A:B!B2)+SUM(D!B2)',
      'SUM(Lost:D!B2)+SUM(Gone:B!B2)+SUM(Gone:Gone!A1)': 'SUM(#REF!)+SUM(#REF!)+SUM(#REF!)',
      'A1:Old!B2': 'A1:\'New one\'!B2',
    };
    Object.entries(cases).forEach(([before, after]) => expect(names.formula(before), before).to.equal(after));
    // a text made to be slow
    const start = Date.now();
    names.formula(`${'\''.repeat(50000)}${'a'.repeat(50000)}${'a:'.repeat(50000)}!`);
    names.formula(`${'"'.repeat(50001)}!${'['.repeat(50000)}`);
    expect(Date.now() - start).to.be.below(3000);
  });

  it('is new in a relative rule for many cells too, and in the rules of a file', async () => {
    const {workbook, sheet, other} = make();
    other.dataValidations.model = {};
    ['D1', 'D2', 'D3'].forEach((address, i) => {
      other.getCell(address).dataValidation = {type: 'custom', formulae: [`Old!A${i + 1}>0`]};
    });
    const one = new ExcelJS.Workbook();
    const file = await workbook.xlsx.writeBuffer();
    const zip = await JSZip.loadAsync(file);
    const name = `xl/worksheets/sheet${other.id}.xml`;
    const xml = await zip.files[name].async('string');
    const rule = '<dataValidations count="1"><dataValidation type="custom" sqref="D2:D9"><formula1>Old!A2&gt;0</formula1></dataValidation></dataValidations>';
    zip.file(name, xml.replace(/<dataValidations.*<\/dataValidations>/, rule));
    await one.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
    one.getWorksheet('Old').name = 'New';
    const found = await texts(one);
    expect(found.xml).to.include('sqref="D2:D9"');
    expect(found.validations).to.deep.equal(['New!A2>0']);
    expect(sheet.name).to.equal('Old');
  });

  it('is new in a file with everything, and its pivot tables do not read other cells', async () => {
    const name = 'xl/pivotCache/pivotCacheDefinition1.xml';
    const cacheOf = async (change, source) => {
      const workbook = await loadAll(parts => {
        replace(parts, name, 'refreshedBy="Ana"', 'refreshedBy="Ana" refreshOnLoad="1"');
        if (source) replace(parts, name, /<cacheSource.*<\/cacheSource>/.exec(parts[name][0])[0], source);
      });
      const data = workbook.getWorksheet('Data');
      for (let row = 1; row <= 9; row++) data.getCell(row, 16).value = row;
      change(data, workbook);
      const file = await write(workbook);
      const text = file.text(file.names.find(one => /pivotCacheDefinition\d+\.xml$/.test(one)));
      return [allOf(text, /<(?:worksheetSource|rangeSet) ([^>]*?)\/>/g), / refreshOnLoad="1"/.test(text)];
    };
    const sets = '<cacheSource type="consolidation"><consolidation><rangeSets count="2"><rangeSet ref="A1:B4" sheet="Data"/><rangeSet ref="C1:D4" sheet="Data"/></rangeSets></consolidation></cacheSource>';
    const gone = data => data.spliceRows(1, 4);
    expect(await cacheOf(() => {})).to.deep.equal([['ref="A1:D4" sheet="Data"'], true]);
    expect(await cacheOf(gone)).to.deep.equal([['ref="A1:D4" sheet="Data"'], false]);
    const both = ['ref="A1:B4" sheet="Data"', 'ref="C1:D4" sheet="Data"'];
    expect(await cacheOf(() => {}, sets)).to.deep.equal([both, true]);
    expect(await cacheOf(gone, sets)).to.deep.equal([both, false]);
    expect(await cacheOf(data => data.spliceColumns(1, 2), sets)).to.deep.equal([['ref="A1:B4" sheet="Data"', 'ref="A1:B4" sheet="Data"'], false]);
    expect(await cacheOf((data, workbook) => workbook.removeWorksheet(data.id), sets)).to.deep.equal([both, false]);
    expect((await cacheOf(data => (data.name = 'New'), sets))[0][0]).to.equal('ref="A1:B4" sheet="New"');
  });

  it('is new in the links of pictures and of the shapes of a file', async () => {
    const drawingRels = 'xl/drawings/_rels/drawing1.xml.rels';
    const links = ['#Pivot!A1', '#\'pivot\'!A1', '#Data!A1', 'https://example.com/#Pivot!A1'];
    const read = async change => {
      const workbook = await loadAll(parts => {
        const more = links.map((link, i) => `<Relationship Id="rId${50 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${link}"${i === 3 ? ' TargetMode="External"' : ''}/>`);
        const shapes = links.map((link, i) => {
          const click = `<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId${50 + i}"/>`;
          return anchor([14 + i, 1], shape(60 + i, `Link ${i}`, 'go').replace('</xdr:cNvPr>', `${click}</xdr:cNvPr>`));
        });
        replace(parts, 'xl/drawings/drawing1.xml', '</xdr:wsDr>', `${shapes.join('')}</xdr:wsDr>`);
        replace(parts, drawingRels, '</Relationships>', `${more.join('')}</Relationships>`);
      });
      change(workbook);
      const file = await write(workbook);
      return Object.keys(file.rels)
        .filter(name => /^xl\/drawings\/drawing\d+\.xml$/.test(name))
        .map(name => Object.values(file.rels[name]).map(({Target}) => decode(Target)).filter(target => target.endsWith('!A1')))
        .find(list => list.length);
    };
    expect(await read(() => {})).to.deep.equal(links);
    const now = await read(workbook => (workbook.getWorksheet('Pivot').name = 'New one'));
    expect(now).to.deep.equal(['#\'New one\'!A1', '#\'New one\'!A1', '#Data!A1', links[3]]);
    expect(await read(workbook => workbook.removeWorksheet('Pivot'))).to.deep.equal(links);

    const names = new SheetNames([{name: 'Old data', now: 'São João'}]);
    expect(names.link('#\'Old%20data\'!A1')).to.equal('#\'S%C3%A3o%20Jo%C3%A3o\'!A1');
    expect(names.link('#Old data!A1')).to.equal('#\'São João\'!A1');
    expect(names.link('#100%!A1')).to.equal('#100%!A1');

    const {workbook, sheet, other} = make();
    const id = workbook.addImage({base64: 'iVBORw0KGgo=', extension: 'png'});
    other.addImage(id, {tl: {col: 0, row: 0}, ext: {width: 9, height: 9}, hyperlinks: {hyperlink: '#Old!A4'}});
    sheet.name = 'New';
    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    expect(await zip.files['xl/drawings/_rels/drawing1.xml.rels'].async('string')).to.include('Target="#New!A4"');
    expect(other.getImages()[0].range.hyperlinks.hyperlink).to.equal('#Old!A4');
  });

  it('does not make Excel read a pivot table again if its source is a name, or is gone', async () => {
    const part = 'xl/pivotCache/pivotCacheDefinition1.xml';
    const isRead = async (name, text, isSet, change) => {
      const workbook = await loadAll(parts => {
        replace(parts, part, 'ref="A1:D4" sheet="Data"', `name="${name}"`);
        if (isSet) replace(parts, part, 'refreshedBy="Ana"', 'refreshedBy="Ana" refreshOnLoad="1"');
        if (text) replace(parts, 'xl/workbook.xml', '<definedName name="Slicer_Region">', `<definedName name="${name}">${text}</definedName><definedName name="Slicer_Region">`);
      });
      change(workbook.getWorksheet('Data'), workbook);
      const file = await write(workbook);
      return [/ refreshOnLoad="1"/.test(file.text(file.names.find(one => /pivotCacheDefinition\d+\.xml$/.test(one)))), decode(file.text('xl/workbook.xml'))];
    };
    const [range, offset] = ['Data!$A$1:$D$4', 'OFFSET(Data!$A$1,0,0,4,4)'];
    const rename = sheet => (sheet.name = 'New');
    const remove = (sheet, workbook) => workbook.removeWorksheet(sheet.id);
    const [isNew, book] = await isRead('Source', range, false, rename);
    expect(isNew).to.equal(false);
    expect(book).to.match(/name="Source">'?New'?!\$A\$1:\$D\$4</);
    // Excel knows better what an OFFSET gives
    expect((await isRead('Source', offset, false, rename))[0]).to.equal(true);
    expect((await isRead('Sales', undefined, false, rename))[0]).to.equal(false);
    for (const isSet of [false, true]) {
      for (const [name, text] of [['Source', range], ['Source', offset], ['Sales', undefined]]) {
        // eslint-disable-next-line no-await-in-loop
        expect((await isRead(name, text, isSet, remove))[0], `${name} ${text}`).to.equal(false);
      }
      const clear = sheet => {
        for (let row = 1; row <= 9; row++) sheet.getCell(row, 16).value = row;
        sheet.spliceRows(1, 4);
      };
      // eslint-disable-next-line no-await-in-loop
      expect((await isRead('Source', range, isSet, clear))[0]).to.equal(false);
    }
  });

  it('is nowhere in a file with everything, for all the sheets', async () => {
    const workbook = await loadAll();
    const names = workbook.worksheets.map(({name}) => name);
    const before = await write(workbook);
    workbook.worksheets.forEach((sheet, i) => (sheet.name = `New ${i}`));
    const after = await write(workbook);
    const find = file => {
    const found = [];
    file.names
      .filter(name => /\.(xml|vml)$/.test(name))
      .forEach(name => {
        const xml = decode(file.text(name));
        names.forEach(old => {
          const text = new RegExp(`(?<![\\w ])'?${old}'?!|(?:sheet|name|sheetName)="${old}"|>${old}<`, 'g');
          (xml.match(text) || []).forEach(one => found.push(`${name}: ${one}`));
        });
      });
    return found;
    };
    expect(find(before)).to.have.length.above(15);
    expect(find(after)).to.deep.equal([]);
  });

  const UNSURE = /name that another sheet had before/;
  const unsureOf = ({warnings}) => warnings.filter(({message}) => UNSURE.test(message)).map(({count}) => count);

  it('that goes from one sheet to another is read as in the last moment with all the sheets of the formula', async () => {
    const run = async (steps, formula, moveFormulas = false) => {
      const workbook = new ExcelJS.Workbook();
      workbook.moveFormulas = moveFormulas;
      const other = workbook.addWorksheet('Other');
      ['Jan', 'Feb'].forEach(name => workbook.addWorksheet(name));
      const put = () => (other.getCell('A1').value = {formula, result: 1});
      put();
      steps.forEach(([from, to]) => {
        if (!from) workbook.addWorksheet(to);
        else if (to === '=') put();
        else if (to) workbook.getWorksheet(from).name = to;
        else workbook.removeWorksheet(from);
      });
      const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
      return [formulasOf(await zip.files['xl/worksheets/sheet1.xml'].async('string'))[0], unsureOf(workbook)];
    };
    const both = [['Feb', 'Mar'], ['Jan', 'Feb']];
    expect(await run(both, 'Jan!A1+Feb!A1')).to.deep.equal(['Feb!A1+Mar!A1', []]);
    expect(await run(both, 'Jan!A1+Feb!A1', true)).to.deep.equal(['Feb!A1+Mar!A1', []]);
    expect(await run(both, 'SUM(Jan:Feb!A1)')).to.deep.equal(['SUM(Feb:Mar!A1)', []]);
    // a text is not a name of a sheet
    expect(await run(both, 'IF(Feb!A1="Jan!A1",1)')).to.deep.equal(['IF(Feb!A1="Jan!A1",1)', [1]]);
    expect(await run(both, 'Feb!A1')).to.deep.equal(['Feb!A1', [1]]);
    expect(await run(both, 'Feb!A1', true)).to.deep.equal(['Mar!A1', []]);
    // written between the two
    const between = [['Feb', 'Mar'], ['', 'Feb'], ['Jan', '='], ['Jan', 'January']];
    expect(await run(between, 'Jan!A1+Feb!A1')).to.deep.equal(['January!A1+Feb!A1', [1]]);
    // one that is gone waits until the file is written
    expect(await run([['', 'Gone'], ['Gone', ''], ...both], 'Jan!A1+Feb!A1', true)).to.deep.equal(['Feb!A1+Mar!A1', []]);
    expect(await run([['Feb', ''], ['Jan', 'Feb']], 'Jan!A1+Feb!A1')).to.deep.equal(['Feb!A1+#REF!', []]);
    expect(await run([['Feb', ''], ['Jan', 'Feb']], 'Jan!A1+Feb!A1', true)).to.deep.equal(['Feb!A1+#REF!', []]);
    expect(await run([['Jan', 'January'], ['Feb', ''], ['', 'Feb']], 'Jan!A1+Feb!A1')).to.deep.equal(['January!A1+Feb!A1', []]);
  });

  it('is the same rule for names, rules and tables, also after the rows of the sheet move', async () => {
    const formula = 'SUM(Jan!$A$5,Feb!$A$5)';
    const workbook = new ExcelJS.Workbook();
    const [jan, feb, other] = ['Jan', 'Feb', 'Other'].map(name => workbook.addWorksheet(name));
    [jan, feb].forEach(sheet => (sheet.getCell('A9').value = 1));
    workbook.definedNames.add('Jan!$A$5', 'both');
    workbook.definedNames.add('Feb!$A$5', 'both');
    workbook.definedNames.setModel([...workbook.definedNames.model, {name: 'calc', ranges: [], formula}]);
    other.getCell('A1').value = {formula, result: 2};
    other.getCell('D1').dataValidation = {type: 'custom', formulae: [`${formula}>0`]};
    other.addConditionalFormatting({ref: 'E1', rules: [{type: 'expression', priority: 1, formulae: [`${formula}>1`], style: {font: {bold: true}}}]});
    other.addTable({name: 'T', ref: 'G1', totalsRow: true, columns: [{name: 'z'}, {name: 'a', totalsRowFunction: 'custom', totalsRowFormula: formula}], rows: [[1, 2]]});
    feb.name = 'Mar';
    jan.name = 'Feb';
    // of a rule and a list of places, as without a new name
    feb.insertRow(1, []);
    const found = await texts(workbook);
    const now = 'SUM(Feb!$A$5,Mar!$A$5)';
    const moved = 'SUM(Feb!$A$5,Mar!$A$6)';
    expect(found.cells).to.deep.equal([now, now]);
    expect(found.table).to.deep.equal([now]);
    expect(found.byName.calc).to.equal(now);
    expect(found.byName.both.replace(/'/g, '').split(',').sort()).to.deep.equal(['Feb!$A$5', 'Mar!$A$6']);
    expect(found.validations).to.deep.equal([`${moved}>0`]);
    expect(found.rules).to.deep.equal([`${moved}>1`]);
    expect(jan.getCell('A5').names).to.deep.equal(['both']);
    expect(feb.getCell('A6').names).to.deep.equal(['both']);
    expect(feb.getCell('A5').names).to.deep.equal([]);
    expect(unsureOf(workbook)).to.deep.equal([]);
  });

  it('of a cell that gets a name later is the one of now, also in a name with old ones', async () => {
    for (const isGone of [false, true]) {
      for (const add of [
        ({workbook}) => workbook.definedNames.add('Feb!$B$1', 'x'),
        ({jan}) => (jan.getCell('B1').names = ['x']),
        ({jan}) => (jan.getCell('B1').name = 'x'),
      ]) {
        const workbook = new ExcelJS.Workbook();
        const [other, jan, feb] = ['Other', 'Jan', 'Feb'].map(name => workbook.addWorksheet(name));
        workbook.definedNames.add('Jan!$A$5', 'x');
        workbook.definedNames.add('Feb!$A$7', 'x');
        if (isGone) workbook.removeWorksheet(feb.id);
        else feb.name = 'Mar';
        jan.name = 'Feb';
        add({workbook, jan});
        expect(jan.getCell('B1').names).to.deep.equal(['x']);
        expect(jan.getCell('A5').names).to.deep.equal(['x']);
        expect(jan.getCell('A7').names).to.deep.equal([]);
        // eslint-disable-next-line no-await-in-loop
        const {byName} = await texts(workbook);
        const list = byName.x.replace(/'/g, '').split(',').sort();
        expect(list).to.deep.equal(['Feb!$A$5', 'Feb!$B$1', ...(isGone ? [] : ['Mar!$A$7'])]);
        expect(unsureOf(workbook)).to.deep.equal([]);
        expect(other.name).to.equal('Other');
      }
    }
  });

  it('gives the warning for a link too, also with moveFormulas', async () => {
    for (const moveFormulas of [false, true]) {
      const workbook = new ExcelJS.Workbook();
      workbook.moveFormulas = moveFormulas;
      const [jan, feb, other] = ['Jan', 'Feb', 'Other'].map(name => workbook.addWorksheet(name));
      other.getCell('A1').value = {text: 'a', hyperlink: '#Jan!A1'};
      other.getCell('A2').value = {text: 'b', hyperlink: '#Feb!A1'};
      other.getCell('A3').value = {text: 'c', hyperlink: 'https://example.com/#Feb!A1'};
      const image = workbook.addImage({base64: 'iVBORw0KGgo=', extension: 'png'});
      other.addImage(image, {tl: {col: 0, row: 0}, ext: {width: 9, height: 9}, hyperlinks: {hyperlink: '#Feb!A4'}});
      feb.name = 'Mar';
      // eslint-disable-next-line no-await-in-loop
      expect((await texts(workbook)).links).to.deep.equal(['Jan!A1', 'Mar!A1']);
      expect(unsureOf(workbook)).to.deep.equal([]);
      jan.name = 'Feb';
      // eslint-disable-next-line no-await-in-loop
      expect((await texts(workbook)).links).to.deep.equal(['Feb!A1', 'Feb!A1']);
      expect(unsureOf(workbook)).to.deep.equal([2]);
    }
  });

  it('with the names of others in it is not one of them', async () => {
    for (const name of ['Jan!Feb', 'Jan,Feb', 'Jan Feb', 'Jan\'Feb', 'Jan;Feb', 'Janu']) {
      for (const isTurned of [false, true]) {
        const workbook = new ExcelJS.Workbook();
        const [jan, feb, both, totals] = ['Jan', 'Feb', name, 'Totals'].map(one => workbook.addWorksheet(one));
        const quoted = `'${name.replace(/'/g, '\'\'')}'`;
        const formulas = ['Jan!A1+Feb!A1', `${quoted}!A1`, `Jan!A1+${quoted}!A1+Feb!A1`];
        const right = ['January!A1+February!A1', 'Combined!A1', 'January!A1+Combined!A1+February!A1'];
        if (isTurned) [formulas, right].forEach(list => list.reverse());
        formulas.forEach((formula, i) => {
          totals.getCell(i + 1, 1).value = {formula, result: 0};
          totals.getCell(i + 1, 3).dataValidation = {type: 'custom', formulae: [formula]};
        });
        both.getCell('A3').name = 'one';
        jan.getCell('A4').name = 'one';
        jan.name = 'January';
        feb.name = 'February';
        both.name = 'Combined';
        both.insertRow(1, ['new']);
        jan.getCell('A9').name = 'one';
        // eslint-disable-next-line no-await-in-loop
        const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
        // eslint-disable-next-line no-await-in-loop
        const [xml, book] = await Promise.all(['worksheets/sheet4', 'workbook'].map(part => zip.files[`xl/${part}.xml`].async('string')));
        expect(formulasOf(xml), name).to.deep.equal(right);
        expect(formulasOf(xml, 'formula1').map(text => text.replace('Combined!A2', 'Combined!A1')), name).to.deep.equal(right);
        const [list] = allOf(book, /<definedName name="one"[^>]*>([^<]*)/g);
        expect(list.replace(/'/g, '').split(',').sort(), name).to.deep.equal(['Combined!$A$4', 'January!$A$4', 'January!$A$9']);
        expect(unsureOf(workbook)).to.deep.equal([]);
      }
    }
    // Excel has no such name, and other programs do
    const names = new SheetNames([{name: 'A:B', now: 'New'}, {name: 'A', now: 'First'}], ['New', 'First', 'B']);
    expect(names.formula('\'A:B\'!A1+A!A1')).to.equal('New!A1+First!A1');
  });

  it('counts each formula once in the warning', async () => {
    const workbook = new ExcelJS.Workbook();
    const [jan, feb, other] = ['Jan', 'Feb', 'Other'].map(name => workbook.addWorksheet(name));
    [1, 'a', true, new Date(Date.UTC(2026, 0, 1)), {error: '#N/A'}, undefined].forEach((result, i) => {
      other.getCell(i + 1, 1).value = {formula: 'Feb!A1', result};
    });
    other.getCell('B1').value = {formula: 'Feb!A1', result: 1, shareType: 'array', ref: 'B1:B2'};
    workbook.definedNames.add('Feb!$A$1', 'x');
    workbook.definedNames.add('Feb!$C$5', 'x');
    feb.name = 'Mar';
    jan.name = 'Feb';
    await workbook.xlsx.writeBuffer();
    expect(unsureOf(workbook)).to.deep.equal([8]);
    await workbook.xlsx.writeBuffer();
    expect(unsureOf(workbook)).to.deep.equal([8]);
  });

  // Each formula knows the sheets that it meant when it was written. After many changes the file says them, or there is
  // a warning. Only of a name whose sheet is gone, and that another sheet got after that, the file says the other sheet
  it('is right after changes in any order, or there is a warning', () => {
    let seed = 7;
    const random = n => {
      seed = (seed * 48271) % 2147483647;
      return seed % n;
    };
    const pools = [
      ['A1', 'Bb', 'C c', 'Dd', 'É\'e'],
      // names that are others together, or the start of others
      ['Jan', 'Feb', 'Jan!Feb', 'Feb!Jan', 'Jan!Feb!Jan'],
      ['Jan,Feb', 'Jan', 'Feb', 'Jan!A1', 'January'],
      ['O\'B', 'O\'\'B', 'B', 'O', 'O B'],
      ['Jan Feb', 'Jan', 'Feb', '"Jan","Feb"', 'Jan;Feb'],
      ['true!Jan', 'Jan', 'false', 'Jan!', '!Jan'],
    ];
    const quoted = name => (/^\w+$/.test(name) && !['A1', 'false'].includes(name) ? name : `'${name.replace(/'/g, '\'\'')}'`);
    const counts = {right: 0, unsure: 0, taken: 0, changed: 0};
    for (let round = 0; round < 1500; round++) {
      const pool = pools[Math.floor(round / 6) % pools.length];
      const workbook = new ExcelJS.Workbook();
      workbook.moveFormulas = round % 3 === 0;
      const cells = workbook.addWorksheet('Cells');
      const free = () => pool.filter(name => !workbook.getWorksheet(name));
      const others = () => workbook.worksheets.slice(1);
      const written = [];
      const since = [];
      const had = new Set();
      const states = [];
      const remember = () => {
        states.push(new Map(others().map(sheet => [quoted(sheet.name), sheet])));
        others().forEach(({id, name}) => [1, 2, 3].forEach(row => had.add(`${id} ${quoted(name)}!A${row}`)));
      };
      const writeOne = () => {
        const all = others();
        if (!all.length) return;
        const sheets = Array.from({length: 1 + random(3)}, () => all[random(all.length)]);
        const formula = sheets.map(({name}, i) => `${quoted(name)}!A${i + 1}`).join('+');
        cells.getCell(written.length + 1, 1).value = {formula: `"${pool[random(5)].replace(/"/g, '""')}!A1"&${formula}`, result: 1};
        written.push(sheets);
        since.push([states.length, sheets.map(({name}) => quoted(name))]);
      };
      [0, 1, 2].forEach(i => workbook.addWorksheet(pool[i]));
      writeOne();
      remember();
      for (let step = 0; step < 8; step++) {
        const [all, names] = [others(), free()];
        const what = random(6);
        if (what < 3 && all.length && names.length) all[random(all.length)].name = names[random(names.length)];
        else if (what === 3 && all.length > 1) workbook.removeWorksheet(all[random(all.length)].id);
        else if (what === 4 && names.length) workbook.addWorksheet(names[random(names.length)]);
        else writeOne();
        remember();
      }
      // as when a file is written
      const copy = new ExcelJS.Workbook();
      copy.model = round % 2 ? v8.deserialize(v8.serialize(workbook.model)) : workbook.model;
      const {model} = copy;
      const names = SheetNames.of(model);
      const now = others();
      written.forEach((sheets, i) => {
        const before = cells.getCell(i + 1, 1).formula;
        const unsure = names ? names.count.unsure : 0;
        const text = names ? names.formula(before) : before;
        const isUnsure = !!names && names.count.unsure > unsure;
        const parts = text.slice(text.indexOf('&') + 1).split('+');
        const right = sheets.map((sheet, k) => (now.includes(sheet) ? `${quoted(sheet.name)}!A${k + 1}` : '#REF!'));
        expect(text.slice(0, text.indexOf('&'))).to.equal(before.slice(0, before.indexOf('&')));
        if (workbook.moveFormulas) expect(isUnsure).to.equal(false);
        if (text !== before) counts.changed++;
        const [first, said] = since[i];
        // a sheet that had the name after the one that is gone
        const isLater = (part, k) =>
          now.some(sheet => sheet !== sheets[k] && `${quoted(sheet.name)}!A${k + 1}` === part && had.has(`${sheet.id} ${current[k]}`));
        const current = before.slice(before.indexOf('&') + 1).split('+');
        if (parts.every((part, k) => part === right[k])) counts.right++;
        else if (parts.every((part, k) => part === right[k] || (right[k] === '#REF!' && isLater(part, k)))) counts.taken++;
        else {
          // only if there was another moment with sheets for all the names, so nobody can know, and with a warning
          const isOther = state => said.every(name => state.has(name)) && said.some((name, k) => state.get(name) !== sheets[k]);
          const isKnown = !isUnsure || !states.slice(first).some(isOther);
          expect(isKnown, `round ${round}: ${before} => ${text}, not ${right.join('+')}`).to.equal(false);
          counts.unsure++;
        }
      });
    }
    expect(counts.right).to.be.above(2500);
    expect(counts.changed).to.be.above(500);
    expect(counts.unsure).to.be.above(50).and.below(counts.right / 4);
    expect(counts.taken).to.be.above(5).and.below(counts.right / 4);
  });

  it('of a sheet that is gone does not keep its cells', () => {
    const {workbook, sheet} = make();
    sheet.name = 'New';
    workbook.removeWorksheet(sheet.id);
    const {_past: past} = workbook._formerNames;
    expect(past.map(({name, sheet: place}) => [name, Object.keys(place)])).to.deep.equal([['Old', ['orderNo']], ['New', ['orderNo']]]);
  });

  it('is new in what a stream writes after that', async () => {
    const {PassThrough} = require('stream');
    const stream = new PassThrough();
    const chunks = [];
    stream.on('data', chunk => chunks.push(chunk));
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useStyles: true});
    const sheet = workbook.addWorksheet('Old');
    sheet.addRow([1]).commit();
    workbook.definedNames.add('Old!$A$1', 'one');
    const other = workbook.addWorksheet('Other');
    const validation = {type: 'list', formulae: ['Old!$A$1:$A$4']};
    other.dataValidations.add('D1', validation);
    const rule = {type: 'expression', priority: 1, formulae: ['Old!$A$1>1'], style: {font: {bold: true}}};
    other.addConditionalFormatting({ref: 'E1', rules: [rule]});
    sheet.name = 'New';
    other.addRow([{formula: 'Old!A1', result: 1}, {text: 'go', hyperlink: '#Old!A1'}, {formula: 'New!A1', result: 1}]).commit();
    await workbook.commit();
    const zip = await JSZip.loadAsync(Buffer.concat(chunks));
    const xml = await zip.files['xl/worksheets/sheet2.xml'].async('string');
    expect(formulasOf(xml)).to.deep.equal(['New!A1', 'New!A1']);
    expect(xml).to.include('location="New!A1"');
    expect(formulasOf(xml, 'formula1')).to.deep.equal(['New!$A$1:$A$4']);
    expect(formulasOf(xml, 'formula')).to.deep.equal(['New!$A$1>1']);
    expect([validation.formulae[0], rule.formulae[0]]).to.deep.equal(['Old!$A$1:$A$4', 'Old!$A$1>1']);
    expect(await zip.files['xl/workbook.xml'].async('string')).to.match(/name="one">(?:'|&apos;)?New(?:'|&apos;)?!\$A\$1</);
  });

  it('gives a warning in a stream too', async () => {
    const {PassThrough} = require('stream');
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream: new PassThrough().resume()});
    const [jan, feb, other] = ['Jan', 'Feb', 'Other'].map(name => workbook.addWorksheet(name));
    feb.name = 'Mar';
    jan.name = 'Feb';
    other.addRow([{formula: 'Feb!A1', result: 1}]).commit();
    other.addRow([{formula: 'Jan!A1+Feb!A1', result: 1}]).commit();
    await workbook.commit();
    expect(unsureOf(workbook)).to.deep.equal([1]);
  });
});
