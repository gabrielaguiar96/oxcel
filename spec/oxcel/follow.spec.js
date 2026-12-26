// All that knows the addresses of cells follows them when rows and columns come and go. The model here is
// a list of rows and one of columns, each a number that never changes.
const {random} = require('./random-sheet');
const {load, partOf, patch, SHEET} = require('./edit-xml');

const ExcelJS = verquire('exceljs');
const colCache = verquire('utils/col-cache');
const {moveFormula} = verquire('utils/move-formula');

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const SIZE = 30;
const letter = n => colCache.n2l(n);

class Lines {
  constructor() {
    this.ids = Array.from({length: SIZE}, (_k, i) => i + 1);
    this.next = 1000;
    this.spans = new Map();
  }

  // the lines from `first` to `last`, and later all that comes between them
  _span(first, last) {
    const key = `${first}:${last}`;
    if (!this.spans.has(key)) this.spans.set(key, new Set(Array.from({length: last - first + 1}, (_k, i) => first + i)));
    return this.spans.get(key);
  }

  // the rows that get other values are the same rows
  splice(start, removed, inserted) {
    const same = Math.min(removed, inserted);
    const news = Array.from({length: inserted - same}, () => this.next++);
    const at = start - 1 + same;
    this.spans.forEach(span => {
      if (removed === same && span.has(this.ids[at - 1]) && span.has(this.ids[at])) news.forEach(id => span.add(id));
    });
    this.ids.splice(at, removed - same, ...news);
  }

  // where the first and the last that are left of some lines are
  find(first, last) {
    const span = this._span(first, last);
    const places = this.ids.map((id, i) => (span.has(id) ? i + 1 : 0)).filter(Boolean);
    return places.length ? [places[0], places[places.length - 1]] : undefined;
  }
}

const range = (rows, columns, $ = '') => {
  if (!rows || !columns) return undefined;
  const at = i => `${$}${letter(columns[i])}${$}${rows[i]}`;
  return rows[0] === rows[1] && columns[0] === columns[1] ? at(0) : `${at(0)}:${at(1)}`;
};

// a range of one cell that was a bigger one says so: B2:B2
const likeBefore = (text, before) => (text && before.includes(':') && !text.includes(':') ? `${text}:${text}` : text);

const isEqualArea = (text, area) => {
  if (!text || !area) return !text === !area;
  const plain = value => value.replace(/\$/g, '');
  const [a, b = a] = plain(text).split(':');
  return plain(area) === (a === b ? a : `${a}:${b}`);
};

const newRow = () => ['new', undefined, 7];

describe('what follows the cells', () => {
  it('goes where a simple model says, after random changes', () => {
    for (let seed = 1; seed <= 300; seed++) {
      const r = random(seed);
      const int = max => Math.floor(r() * max);
      const workbook = new ExcelJS.Workbook();
      workbook.moveFormulas = true;
      const worksheet = workbook.addWorksheet('It\'s 1');
      const other = workbook.addWorksheet('Other');
      for (let i = 1; i <= SIZE; i++) worksheet.getCell(i, 1).value = i;

      const box = () => {
        const [top, left] = [1 + int(SIZE), 1 + int(SIZE)];
        return {top, left, bottom: Math.min(SIZE, top + int(8)), right: Math.min(SIZE, left + int(8))};
      };
      const ref = ({top, left, bottom, right}, $) => range([top, bottom], [left, right], $);
      const list = Array.from({length: 6}, box);
      const [name, rule, formatting, filter, print, cells] = list;
      workbook.definedNames.add(`'It''s 1'!${ref(name, '$')}`, 'name');
      worksheet.dataValidations.add(ref(rule), {type: 'list', formulae: [ref(cells, '$')]});
      worksheet.addConditionalFormatting({ref: ref(formatting), rules: [{type: 'expression', formulae: [`SUM(${ref(cells, '$')})>1`], style: {}}]});
      worksheet.autoFilter = seed % 2
        ? `${letter(filter.left)}${filter.top}:${letter(filter.right)}${filter.bottom}`
        : {from: {row: filter.top, column: filter.left}, to: `${letter(filter.right)}${filter.bottom}`};
      worksheet.pageSetup.printArea = `${letter(print.left)}${print.top}:${letter(print.right)}${print.bottom}`;
      worksheet.pageSetup.printTitlesRow = `${print.top}:${print.bottom}`;
      worksheet.pageSetup.printTitlesColumn = `${letter(print.left)}:${letter(print.right)}`;
      other.getCell('A1').value = {formula: `SUM('It''s 1'!${ref(cells)})+${ref(cells)}`, result: 5};
      // each cell of the diagonal looks at another row and column
      const looks = Array.from({length: SIZE}, (_k, i) => ({at: i + 1, to: box()}));
      looks.forEach(({at, to}) => {
        worksheet.getCell(at, at).value = {formula: `1+${ref(to)}&"A1"`, result: 1};
      });

      // something always comes in the place of what goes away
      worksheet.getCell(99, 99).value = 'end';

      const rows = new Lines();
      const columns = new Lines();
      [...list, ...looks.map(({to}) => to)].forEach(({top, left, bottom, right}) => {
        rows.find(top, bottom);
        columns.find(left, right);
      });
      const steps = [];
      for (let i = 0; i < 4; i++) {
        const [start, removed, inserted] = [1 + int(SIZE - 4), int(5), int(4)];
        const isRow = r() < 0.6;
        const news = Array.from({length: inserted}, newRow);
        worksheet[isRow ? 'spliceRows' : 'spliceColumns'](start, removed, ...news);
        (isRow ? rows : columns).splice(start, removed, inserted);
        steps.push([isRow ? 'rows' : 'columns', start, removed, inserted]);
      }

      const now = ({top, left, bottom, right}, $) => range(rows.find(top, bottom), columns.find(left, right), $);
      const about = `seed ${seed}: ${JSON.stringify(steps)}`;
      const [names] = workbook.definedNames.model;
      expect(names ? names.ranges : [], about).to.deep.equal(now(name) ? [`'It''s 1'!${now(name, '$')}`] : []);
      const rules = Object.keys(worksheet.dataValidations.model);
      const target = likeBefore(now(cells, '$'), ref(cells)) || '#REF!';
      expect(rules.length > 0, about).to.equal(!!now(rule));
      if (now(rule)) {
        expect(rules, about).to.deep.equal([now(rule)]);
        expect(worksheet.dataValidations.find(rules[0]).formulae, about).to.deep.equal([target]);
      }
      expect(worksheet.conditionalFormattings.map(one => [one.ref, one.rules[0].formulae[0]]), about).to.deep.equal(
        now(formatting) ? [[likeBefore(now(formatting), ref(formatting)), `SUM(${target})>1`]] : []
      );
      const {autoFilter} = worksheet;
      const place = end => (typeof end === 'string' ? end : letter(end.column) + end.row);
      const filterText = autoFilter && typeof autoFilter === 'object' ? `${place(autoFilter.from)}:${place(autoFilter.to)}` : autoFilter;
      expect(isEqualArea(filterText, now(filter)), `${about} ${filterText}`).to.equal(true);
      const {printArea, printTitlesRow, printTitlesColumn} = worksheet.pageSetup;
      expect(isEqualArea(printArea, now(print)), `${about} ${printArea}`).to.equal(true);
      const [titles, titleColumns] = [rows.find(print.top, print.bottom), columns.find(print.left, print.right)];
      expect(printTitlesRow, about).to.equal(titles && titles.join(':'));
      expect(printTitlesColumn, about).to.equal(titleColumns && titleColumns.map(letter).join(':'));

      const sum = now(cells);
      expect(other.getCell('A1').formula, about).to.equal(`SUM('It''s 1'!${likeBefore(sum, ref(cells)) || '#REF!'})+${ref(cells)}`);
      const same = (axis, at) => {
        // the values of the rows that are replaced go away
        let here = at;
        steps.forEach(([own, start, removed, inserted]) => {
          if (own !== axis || here === undefined || here < start) return;
          here = here < start + removed ? undefined : here + inserted - removed;
        });
        return here;
      };
      looks.forEach(({at, to}) => {
        const [row, column] = [same('rows', at), same('columns', at)];
        if (!row || !column) return;
        const text = now(to);
        const full = likeBefore(text, ref(to));
        expect(worksheet.getCell(row, column).formula, `${about} ${at}`).to.equal(`1+${full || '#REF!'}&"A1"`);
      });
    }
  });

  // what a rule says for each cell, from the XML: its formula is written for the first cell of a range
  const formulasByCell = (xml, element, attribute, formula) => {
    const cells = {};
    const find = new RegExp(`<${element}[^>]*\\s${attribute}="([^"]*)"[^>]*>(.*?)</${element}>`, 'g');
    for (let match = find.exec(xml); match; match = find.exec(xml)) {
      const [, sqref, inner] = match;
      const [, text] = new RegExp(`<${formula}>(.*?)</${formula}>`).exec(inner);
      const areas = sqref.split(' ').map(one => colCache.decode(one.includes(':') ? one : `${one}:${one}`));
      const [{top, left}] = areas;
      areas.forEach(area => {
        for (let row = area.top; row <= area.bottom; row++) {
          for (let col = area.left; col <= area.right; col++) {
            cells[letter(col) + row] = moveFormula(text, row - top, col - left);
          }
        }
      });
    }
    return cells;
  };

  it('keeps the rules of each cell about its own row and column', async () => {
    for (let seed = 1; seed <= 60; seed++) {
      const r = random(seed);
      const int = max => Math.floor(r() * max);
      const workbook = new ExcelJS.Workbook();
      workbook.moveFormulas = true;
      let worksheet = workbook.addWorksheet('S');
      for (let row = 1; row <= 20; row++) {
        for (let col = 1; col <= 8; col++) worksheet.getCell(row, col).value = 1;
        // the same formula in a cell, that shows where each rule must be
        worksheet.getCell(row, 12).value = {formula: `$H${row}+D$2+Other!$B${row}`};
        worksheet.getCell(row, 13).value = {formula: `$H${row}+D$2+Other!$B${row}`};
      }
      workbook.addWorksheet('Other');
      const formulae = ['$H5+D$2+Other!$B5'];
      const kind = seed % 3;
      const rule = {type: 'custom', formulae};
      const own = worksheet;
      if (kind === 0) own.dataValidations.add('L5:M15', rule);
      else {
        // each cell has its own rule, or all have the same one
        for (let row = 5; row <= 15; row++) {
          own.getCell(row, 12).dataValidation = kind === 1 ? {...rule, formulae: [...formulae]} : rule;
          own.getCell(row, 13).dataValidation = kind === 1 ? {...rule, formulae: [...formulae]} : rule;
        }
      }
      worksheet.addConditionalFormatting({ref: 'L5:M15', rules: [{type: 'expression', formulae, style: {font: {bold: true}}}]});
      if (seed % 2) {
        worksheet = (await load(await workbook.xlsx.writeBuffer())).getWorksheet('S');
        worksheet.workbook.moveFormulas = true;
      }
      const steps = [];
      for (let i = 0; i < 3; i++) {
        const [start, removed, inserted] = [3 + int(14), int(3), int(3)];
        // the rows that go away take the formulas of the cells with them
        const net = removed && inserted ? [start, 0, inserted] : [start, removed, inserted];
        worksheet.spliceRows(...net.slice(0, 2), ...Array.from({length: net[2]}, () => ['x']));
        steps.push(net);
        // to the left of the rules, and not a column that they look at
        if (r() < 0.5) worksheet.spliceColumns(3, 0, ['x']);
        else worksheet.spliceColumns(1, 0);
      }
      const about = `seed ${seed}: ${JSON.stringify(steps)}`;
      const xml = await partOf(worksheet.workbook, SHEET);
      const results = {
        validations: formulasByCell(xml, 'dataValidation', 'sqref', 'formula1'),
        formats: formulasByCell(xml, 'conditionalFormatting', 'sqref', 'formula'),
      };
      Object.keys(results).forEach(name => {
        const cells = results[name];
        expect(Object.keys(cells).length, `${about} ${name}`).to.be.above(0);
        let checked = 0;
        Object.keys(cells).forEach(address => {
          const {formula} = worksheet.getCell(address);
          if (!formula || address.startsWith('M')) return;
          checked++;
          // the place in the other sheet did not move, so it is right for most of the cells only
          const relative = text => text.replace(/\+Other.*/, '').replace(/[A-Z]+(?=\$)/, '');
          expect(relative(cells[address]), `${about} ${name} ${address}`).to.equal(relative(formula));
        });
        expect(checked, `${about} ${name}`).to.be.above(0);
      });
    }
  });

  it('gives shared formulas the same formulas as to others', () => {
    const formulas = ['A1*2', 'SUM(A$1:A1)', 'A3-B1', 'Other!A2+$A$5', 'SUM(A1:B3)+C$9', 'SUM(1:1)+SUM(A:A)'];
    for (let seed = 1; seed <= 200; seed++) {
      const r = random(seed);
      const int = max => Math.floor(r() * max);
      const make = isShared => {
        const workbook = new ExcelJS.Workbook();
        workbook.moveFormulas = true;
        const worksheet = workbook.addWorksheet('S');
        const other = workbook.addWorksheet('Other');
        for (let row = 1; row <= 20; row++) worksheet.getCell(row, 1).value = other.getCell(row, 1).value = row;
        const fill = (sheet, text) => {
          if (isShared) {
            sheet.fillFormula('E4:F15', text, () => 1);
            return;
          }
          for (let row = 4; row <= 15; row++) {
            for (let col = 5; col <= 6; col++) sheet.getCell(row, col).value = {formula: moveFormula(text, row - 4, col - 5), result: 1};
          }
        };
        fill(worksheet, formulas[seed % formulas.length]);
        fill(other, formulas[seed % formulas.length].replace('Other!', '').replace(/A(?=[\d$])/, 'S!A'));
        return workbook;
      };
      const books = [make(true), make(false)];
      const steps = [];
      for (let i = 0; i < 3; i++) {
        const [start, removed, inserted] = [1 + int(16), int(3), int(3)];
        const method = r() < 0.7 ? 'spliceRows' : 'spliceColumns';
        steps.push([method, start, removed, inserted]);
        books.forEach(book => book.getWorksheet('S')[method](start, removed, ...Array.from({length: inserted}, () => ['x'])));
      }
      const all = books.map(book =>
        book.worksheets.map(sheet => {
          const found = {};
          sheet.eachRow(row => row.eachCell(cell => cell.formula && (found[cell.address] = [cell.formula, cell.result])));
          return found;
        })
      );
      expect(all[0], `seed ${seed}: ${JSON.stringify(steps)}`).to.deep.equal(all[1]);
    }
  });

  const book = (rows = 10) => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    for (let i = 1; i <= rows; i++) worksheet.addRow([i, i, i, i]);
    return {workbook, worksheet};
  };

  it('leaves the formulas of cells and names as they are without the option', () => {
    const {workbook, worksheet} = book();
    worksheet.getCell('F1').value = {formula: 'SUM(A1:A9)', result: 45};
    workbook.definedNames.model = [
      {name: 'calculated', ranges: [], formula: 'OFFSET(S!$A$5,1,0)'},
      {name: 'columns', ranges: [], formula: 'S!$B:$C'},
      {name: 'relative', ranges: [], formula: 'S!A5,S!$B$5'},
    ];
    worksheet.insertRow(3, ['x']);
    worksheet.spliceColumns(1, 0, []);
    expect(workbook.moveFormulas).to.equal(false);
    expect(worksheet.getCell('G1').value).to.deep.equal({formula: 'SUM(A1:A9)', result: 45});
    expect(workbook.definedNames.model.map(({formula}) => formula)).to.deep.equal([
      'OFFSET(S!$A$5,1,0)',
      'S!$C:$D',
      // one without a $ is about the cell that uses the name
      'S!A5,S!$C$6',
    ]);
    workbook.moveFormulas = true;
    worksheet.insertRow(3, ['x']);
    expect(worksheet.getCell('G1').formula).to.equal('SUM(A1:A10)');
    expect(workbook.definedNames.model[0].formula).to.equal('OFFSET(S!$A$6,1,0)');
  });

  it('keeps the option when it reads a file, and moves its formulas in other sheets', async () => {
    const {workbook, worksheet} = book();
    const other = workbook.addWorksheet('My Other');
    other.getCell('A1').value = {formula: 'S!A5+$S$5+SUM(S!$A$1:$A$9)+[1]S!A5+Jan:S!A5+"S!A5"+s!A5', result: 1};
    other.getCell('B1').value = {formula: 'SUM(S!5:7)', result: 2};
    worksheet.getCell('F1').value = {formula: 'SUM(A2:A4)', result: 9};
    worksheet.getCell('F2').value = {formula: 'A3', result: 3};
    worksheet.getCell('F9').value = {formula: '_xlfn._xlws.SORT(A2:A4)', result: 2, shareType: 'array', ref: 'F9:F11', isDynamic: true};
    const buffer = await workbook.xlsx.writeBuffer();
    const again = new ExcelJS.Workbook();
    again.moveFormulas = true;
    await again.xlsx.load(buffer);
    expect(again.moveFormulas).to.equal(true);
    const sheet = again.getWorksheet('S');
    sheet.spliceRows(3, 1);
    const read = (await load(await again.xlsx.writeBuffer()));
    const cell = (name, address) => read.getWorksheet(name).getCell(address);
    expect(cell('My Other', 'A1').formula).to.equal('S!A4+$S$5+SUM(S!$A$1:$A$8)+[1]S!A5+Jan:S!A5+"S!A5"+s!A4');
    // the values of the cells that went away are in the old results
    expect(cell('My Other', 'A1').result).to.equal(undefined);
    expect(cell('My Other', 'B1').value).to.deep.equal({formula: 'SUM(S!4:6)', result: 2});
    expect(cell('S', 'F1').value).to.deep.equal({formula: 'SUM(A2:A3)'});
    expect(cell('S', 'F2').value).to.deep.equal({formula: '#REF!'});
    expect(cell('S', 'F8').formula).to.equal('_xlfn._xlws.SORT(A2:A3)');
    expect(cell('S', 'F8').value.ref).to.equal('F8:F10');
  });

  it('does not change what the new rows say, and a row that gets other values is the same row', () => {
    const {workbook, worksheet} = book();
    workbook.moveFormulas = true;
    worksheet.getCell('F1').value = {formula: 'A5+A6'};
    worksheet.getCell('B5').name = 'five';
    worksheet.getCell('C5').dataValidation = {type: 'whole', operator: 'greaterThan', formulae: ['$A$6']};
    worksheet.spliceRows(5, 1, [{formula: 'A6*2'}, 'b', 'c'], [{formula: 'A7*2'}]);
    expect(worksheet.getCell('F1').formula).to.equal('A5+A7');
    expect(worksheet.getCell('A5').formula).to.equal('A6*2');
    expect(worksheet.getCell('A6').formula).to.equal('A7*2');
    expect(worksheet.getCell('B5').names).to.deep.equal(['five']);
    expect(worksheet.getCell('C5').dataValidation.formulae).to.deep.equal(['$A$7']);
    expect(worksheet.getCell('C6').dataValidation).to.equal(undefined);
  });

  it('gives the copies of a row its rules, and its formulas as Excel copies them', async () => {
    const make = isOn => {
      const {workbook, worksheet} = book();
      workbook.moveFormulas = isOn;
      worksheet.getCell('F4').value = {formula: 'A4*$B$1+A5', result: 1};
      worksheet.getCell('B2').dataValidation = {type: 'list', formulae: ['"a,b"']};
      worksheet.getCell('B3').dataValidation = {type: 'list', formulae: ['"a,b"']};
      worksheet.getCell('B4').dataValidation = {type: 'list', formulae: ['"a,b"']};
      worksheet.addConditionalFormatting({ref: 'A2:D4', rules: [{type: 'expression', formulae: ['$A2>1'], style: {}}]});
      return worksheet;
    };
    const worksheet = make(true);
    worksheet.duplicateRow(4, 2, true);
    expect(['F4', 'F5', 'F6'].map(address => worksheet.getCell(address).formula)).to.deep.equal([
      'A4*$B$1+A7',
      'A5*$B$1+A8',
      'A6*$B$1+A9',
    ]);
    expect(await partOf(worksheet.workbook, SHEET)).to.contain('sqref="B2:B6"');
    expect(worksheet.conditionalFormattings[0].ref).to.equal('A2:D6');
    // the copies take the place of other rows
    worksheet.duplicateRow(4, 1, false);
    expect(worksheet.getCell('F5').formula).to.equal('A5*$B$1+A8');
    expect(worksheet.conditionalFormattings[0].ref).to.equal('A2:D6');

    const off = make(false);
    off.duplicateRow(4, 1, true);
    expect(off.getCell('F5').formula).to.equal('A4*$B$1+A5');
  });

  it('does not touch the sheet that a copy comes from, nor the objects of the user', () => {
    const {workbook, worksheet} = book();
    const rule = {type: 'custom', formulae: ['$A$5>1']};
    const formatting = {ref: 'A5:B6', rules: [{type: 'expression', formulae: ['$A5>1'], style: {}}]};
    const filter = {from: 'A1', to: {row: 5, column: 2}};
    worksheet.getCell('A5').dataValidation = rule;
    worksheet.getCell('A6').dataValidation = rule;
    worksheet.addConditionalFormatting(formatting);
    worksheet.autoFilter = filter;
    worksheet.pageSetup.printArea = 'A1:B5';
    const copy = workbook.addWorksheet('Copy');
    copy.model = {...worksheet.model, name: 'Copy', id: copy.id};
    const before = JSON.stringify([rule, formatting, filter, worksheet.pageSetup, worksheet.dataValidations.model]);
    copy.insertRow(2, ['x']);
    expect(JSON.stringify([rule, formatting, filter, worksheet.pageSetup, worksheet.dataValidations.model])).to.equal(before);
    expect(worksheet.conditionalFormattings).to.deep.equal([formatting]);
    expect(copy.conditionalFormattings.map(({ref, rules}) => [ref, rules[0].formulae])).to.deep.equal([['A6:B7', ['$A6>1']]]);
    expect(copy.autoFilter).to.deep.equal({from: 'A1', to: {row: 6, column: 2}});
    expect(copy.pageSetup.printArea).to.equal('A1:B6');
    expect(Object.keys(copy.dataValidations.model)).to.deep.equal(['A6', 'A7']);
    expect(copy.getCell('A6').dataValidation.formulae).to.deep.equal(['$A$6>1']);
  });

  it('leaves the cells of a copy of the sheet where they are', async () => {
    const {workbook, worksheet} = book(4);
    workbook.moveFormulas = true;
    const values = {
      A5: {error: '#N/A'},
      B5: {text: 'a', hyperlink: 'http://a.b'},
      C5: {richText: [{text: 'q'}]},
      D5: {formula: 'A9+B8', shareType: 'shared', ref: 'D5:D6'},
      D6: {sharedFormula: 'D5'},
      E5: {formula: 'A9:A10', shareType: 'array', ref: 'E5:E6'},
    };
    Object.keys(values).forEach(address => {
      worksheet.getCell(address).value = values[address];
    });
    const copy = workbook.addWorksheet('Copy');
    copy.model = {...worksheet.model, name: 'Copy', id: copy.id};
    const read = sheet => Object.keys(values).map(address => {
      const cell = sheet.getCell(address);
      return [cell.address, cell.model.address, cell.formula, cell.text, cell.value.ref];
    });
    const before = read(copy);
    worksheet.insertRow(2, ['x']);
    worksheet.spliceRows(9, 1);
    expect(read(copy)).to.deep.equal(before);
    expect(['D6', 'D7'].map(address => worksheet.getCell(address).formula)).to.deep.equal(['A9+#REF!', 'A10+B9']);
    const again = await load(await workbook.xlsx.writeBuffer());
    expect(again.getWorksheet('Copy').getCell('D6').formula).to.equal('A10+B9');
  });

  it('takes the breaks, notes and pictures of cells of a file, and not those of a copy of the sheet', async () => {
    const {workbook, worksheet} = book();
    const imageId = workbook.addImage({base64: PNG, extension: 'png'});
    worksheet.getCell('B6').note = {texts: [{text: 'a'}], editAs: 'twoCells', size: {width: 200, height: 90}};
    worksheet.getCell('C6').value = {error: '#VALUE!', imageId};
    worksheet.getRow(6).addPageBreak();
    worksheet.pageSetup.printArea = 'A1:B4&&C5:D9';
    worksheet.pageSetup.printTitlesColumn = 'B:C';
    const xml = '<colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>';
    const buffer = await patch(await workbook.xlsx.writeBuffer(), {
      [SHEET]: text => text.replace(/<\/rowBreaks>/, `</rowBreaks>${xml}`),
    });
    const read = await load(buffer);
    const sheet = read.getWorksheet('S');
    const copy = read.addWorksheet('Copy');
    copy.model = {...sheet.model, name: 'Copy', id: copy.id};
    const {note} = sheet.getCell('B6');
    sheet.insertRow(3, ['x']);
    sheet.spliceColumns(1, 0, []);
    const again = await load(await read.xlsx.writeBuffer());
    const texts = {S: await partOf(read, SHEET), Copy: await partOf(read, `xl/worksheets/sheet${copy.id}.xml`)};
    const check = (name, [noteAt, pictureAt, row, column, area, titles]) => {
      const now = again.getWorksheet(name);
      expect(now.getCell(noteAt).note, name).to.deep.equal(note);
      expect(now.getCell(pictureAt).value, name).to.deep.include({error: '#VALUE!'});
      expect(now.getCell(pictureAt).value.imageId, name).to.be.a('number');
      expect(now.rowBreaks.map(({id}) => id), name).to.deep.equal([row]);
      // these are kept, and not in the model
      expect(texts[name], name).to.contain(xml.replace('"3"', `"${column}"`));
      expect(now.pageSetup.printArea, name).to.equal(area);
      expect(now.pageSetup.printTitlesColumn, name).to.equal(titles);
    };
    check('S', ['C7', 'D7', 7, 4, 'B1:C5&&D6:E10', 'C:D']);
    check('Copy', ['B6', 'C6', 6, 3, 'A1:B4&&C5:D9', 'B:C']);
  });

  it('follows with the rules of other sheets, and with those of the extensions', async () => {
    const {workbook, worksheet} = book();
    const other = workbook.addWorksheet('Other');
    other.getCell('A1').dataValidation = {type: 'list', formulae: ['S!$A$2:$A$9']};
    other.getCell('A2').value = 3;
    other.addConditionalFormatting({
      ref: 'A2:A9',
      rules: [
        {type: 'expression', x14Id: '{1}', formulae: ['A2=S!$A$5'], style: {}},
        {type: 'dataBar', cfvo: [{type: 'formula', value: 'S!$A$5'}, {type: 'num', value: 10}], color: {argb: 'FF00FF00'}},
      ],
    });
    worksheet.insertRow(3, ['x']);
    expect(other.getCell('A1').dataValidation.formulae).to.deep.equal(['S!$A$2:$A$10']);
    const [{rules}] = other.conditionalFormattings;
    expect(rules[0].formulae).to.deep.equal(['A2=S!$A$6']);
    expect(rules[1].cfvo).to.deep.equal([{type: 'formula', value: 'S!$A$6'}, {type: 'num', value: 10}]);
    const again = await load(await workbook.xlsx.writeBuffer());
    expect(again.getWorksheet('Other').getCell('A1').dataValidation.formulae).to.deep.equal(['S!$A$2:$A$10']);
  });

  it('moves a hole in a validation, and one of a whole column', () => {
    const {worksheet} = book();
    worksheet.dataValidations.add('A2:A1048576', {type: 'whole', operator: 'greaterThan', formulae: [1]});
    worksheet.dataValidations.add('C:C', {type: 'whole', operator: 'greaterThan', formulae: ['C1']});
    worksheet.dataValidations.remove('A5');
    worksheet.spliceRows(3, 1);
    worksheet.insertRow(1, ['x']);
    const rules = worksheet.dataValidations;
    expect(['A2', 'A3', 'A5', 'A6', 'C1'].map(address => !!rules.find(address))).to.deep.equal([false, true, false, true, true]);
    expect(Object.keys(rules.model)).to.deep.equal(['A3:A1048576', 'C1:C1048576', 'A5']);
  });

  it('makes a name bigger in all its shapes', () => {
    [2, 30000].forEach(added => {
      const {workbook, worksheet} = book(4);
      ['S!$C$1:$C$4', 'S!$A$1', 'S!$A$3:$B$4'].forEach(place => workbook.definedNames.add(place, 'n'));
      const shown = ['new', undefined, 7];
      worksheet.spliceRows(2, 0, ...Array.from({length: added}, () => shown));
      const last = 4 + added;
      expect(worksheet.getCell(last, 3).names).to.deep.equal(['n']);
      expect(worksheet.getCell(3, 3).names).to.deep.equal(['n']);
      expect(worksheet.getCell(2, 1).names).to.deep.equal([]);
      worksheet.spliceColumns(3, 1);
      expect(worksheet.getCell(3, 3).names).to.deep.equal([]);
      expect(worksheet.getCell(last, 2).names).to.deep.equal(['n']);
    });
  });

  describe('with the pictures', () => {
    // [first row, its offset, last row, its offset], from 0
    const place = ({range: {tl, br}}) =>
      br ? [tl.nativeRow, tl.nativeRowOff, br.nativeRow, br.nativeRowOff] : [tl.nativeRow, tl.nativeRowOff];
    const corner = (row, off) => ({nativeCol: 1, nativeColOff: 0, nativeRow: row, nativeRowOff: off});
    const start = () => {
      const {workbook, worksheet} = book();
      worksheet.getCell('Z99').value = 'end';
      const id = workbook.addImage({base64: PNG, extension: 'png'});
      const add = area => worksheet.addImage(id, area);
      add({tl: corner(4, 50), br: corner(8, 60), editAs: 'twoCell'});
      add({tl: corner(4, 50), br: corner(8, 60)});
      add({tl: corner(4, 50), br: corner(8, 60), editAs: 'absolute'});
      add({tl: corner(4, 50), ext: {width: 10, height: 10}});
      add('B5:C8');
      return {workbook, worksheet, places: () => worksheet.getImages().map(place)};
    };

    it('moves them as they say', async () => {
      // the rows of the pictures are 5 to 9
      const cases = [
        ['above', [2, 0, []], [5, 50, 9, 60], [5, 50, 9, 60], [5, 50], [5, 0, 9, 0]],
        ['at the first row', [5, 0, []], [5, 50, 9, 60], [5, 50, 9, 60], [5, 50], [5, 0, 9, 0]],
        ['inside', [7, 0, [], []], [4, 50, 10, 60], [4, 50, 8, 60], [4, 50], [4, 0, 8, 0]],
        ['below', [10, 0, []], [4, 50, 8, 60], [4, 50, 8, 60], [4, 50], [4, 0, 8, 0]],
        ['less inside', [6, 2], [4, 50, 6, 60], [4, 50, 8, 60], [4, 50], [4, 0, 8, 0]],
        ['less at the start', [4, 3], [3, 0, 5, 60], [3, 0, 7, 10], [3, 0], [3, 0, 7, 0]],
        ['less at the end', [8, 5], [4, 50, 7, 0], [4, 50, 8, 60], [4, 50], [4, 0, 8, 0]],
        ['none', [3, 9], [2, 0, 2, 0], [2, 0, 6, 10], [2, 0], [2, 0, 6, 0]],
        ['other values', [5, 1, ['x']], [4, 50, 8, 60], [4, 50, 8, 60], [4, 50], [4, 0, 8, 0]],
      ];
      for (const [name, change, twoCell, oneCell, sized, area] of cases) {
        const {workbook, worksheet, places} = start();
        worksheet.spliceRows(...change);
        const all = [twoCell, oneCell, [4, 50, 8, 60], sized, area];
        expect(places(), name).to.deep.equal(all);
        // eslint-disable-next-line no-await-in-loop
        const again = await load(await workbook.xlsx.writeBuffer());
        expect(again.getWorksheet('S').getImages().map(place), name).to.deep.equal(all);
      }
    });

    // the rows have 15 points, that is 20 pixels, or 60, that is 80
    const PIXEL = 9525;
    const tall = tallRows => {
      const {workbook, worksheet} = start();
      worksheet._media = [];
      tallRows.forEach(row => (worksheet.getRow(row).height = 60));
      const id = workbook.addImage({base64: PNG, extension: 'png'});
      const add = area => worksheet.addImage(id, area);
      const area = {tl: corner(3, 0), br: corner(6, 10 * PIXEL)};
      ['twoCell', 'oneCell', 'absolute'].forEach(editAs => add({...area, editAs}));
      return {workbook, worksheet, add, area, places: () => worksheet.getImages().map(place)};
    };
    const pixels = (...values) => values.map((value, i) => (i % 2 ? value * PIXEL : value));

    it('and keeps their size and place if the rows are not all the same', async () => {
      const cases = [
        [[1], worksheet => worksheet.insertRow(1, []), pixels(4, 0, 7, 10), pixels(4, 0, 7, 10), pixels(3, 0, 6, 10)],
        [[1, 2], worksheet => worksheet.spliceRows(1, 1), pixels(2, 0, 5, 10), pixels(2, 0, 5, 10), pixels(6, 0, 9, 10)],
        [[5], worksheet => worksheet.insertRow(5, []), pixels(3, 0, 7, 10), pixels(3, 0, 6, 10), pixels(3, 0, 6, 10)],
        [[5], worksheet => worksheet.spliceRows(5, 1), pixels(3, 0, 5, 10), pixels(3, 0, 9, 10), pixels(3, 0, 9, 10)],
        // the copy is tall too
        [[5], worksheet => worksheet.duplicateRow(5, 1, true), pixels(3, 0, 7, 10), pixels(3, 0, 5, 30), pixels(3, 0, 5, 30)],
      ];
      for (const [rows, change, ...expected] of cases) {
        const {workbook, worksheet, places} = tall(rows);
        change(worksheet);
        expect(places(), `${change}`).to.deep.equal(expected);
        // eslint-disable-next-line no-await-in-loop
        const again = await load(await workbook.xlsx.writeBuffer());
        expect(again.getWorksheet('S').getImages().map(place), `${change}`).to.deep.equal(expected);
      }
    });

    it('that have a size and no end', () => {
      const {worksheet, add} = tall([1]);
      worksheet._media = [];
      const ext = {width: 100, height: 70};
      ['twoCell', 'oneCell', 'absolute'].forEach(editAs => add({tl: corner(3, 0), ext, editAs}));
      const now = () => worksheet.getImages().map(({range: {tl, ext: size}}) => [tl.nativeRow, tl.nativeRowOff, size]);
      worksheet.insertRow(5, []);
      expect(now()).to.deep.equal([[3, 0, {width: 100, height: 90}], [3, 0, ext], [3, 0, ext]]);
      worksheet.insertRow(1, []);
      expect(now()).to.deep.equal([[4, 0, {width: 100, height: 90}], [4, 0, ext], [3, 0, ext]]);
      worksheet.spliceRows(2, 1);
      expect(now()).to.deep.equal([[3, 0, {width: 100, height: 90}], [3, 0, ext], [6, 0, ext]]);
      worksheet.spliceColumns(2, 0, []);
      expect(ext).to.deep.equal({width: 100, height: 70});
    });

    it('and their columns', () => {
      const {worksheet} = start();
      worksheet.spliceColumns(1, 0, [], []);
      worksheet.spliceColumns(2, 1);
      const columns = worksheet.getImages().map(({range: {tl, br}}) => [tl.nativeCol, br && br.nativeCol]);
      expect(columns).to.deep.equal([[2, 2], [2, 2], [1, 1], [2, undefined], [2, 4]]);
    });
  });
});
