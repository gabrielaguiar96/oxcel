// A rule about the cells of another sheet: only one of the two sheets changes, so the rule gets parts where its cells
// need another formula
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');
const {parse} = verquire('utils/references');
const {shiftFormula} = verquire('utils/splice-references');

const LAST = 30;

// row => the formula that its rule has for it, from [{ref, formula}] with the formula for the first cell of the ref
const spread = list => {
  const rows = new Map();
  list.forEach(({ref, formula, origin}) => {
    const {refs} = parse(ref);
    const first = origin || refs[0].row;
    refs.forEach(({row, endRow = row}) => {
      for (let r = row; r <= endRow; r++) {
        expect(rows.has(r), `row ${r} is there twice`).to.equal(false);
        rows.set(r, shiftFormula(parse(formula), r - first, 0).text);
      }
    });
  });
  return rows;
};

const formatsOf = sheet =>
  spread(
    sheet.conditionalFormattings.flatMap(({ref, rules}) =>
      rules.filter(({type}) => type === 'expression').map(({formulae}) => ({ref, formula: formulae[0]}))
    )
  );

// in the file, for the model does not say which cell a formula is for
const validationsOf = async workbook => {
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const xml = await zip.files[`xl/worksheets/sheet${workbook.getWorksheet('New').id}.xml`].async('string');
  return spread(
    [...xml.matchAll(/<dataValidation [^>]*sqref="([^"]*)"[^>]*><formula1>([^<]*)</g)].map(([, ref, formula]) => ({
      ref,
      formula: formula.replace(/&gt;/g, '>'),
    }))
  );
};

const make = (distance, ref = `A5:A${LAST}`) => {
  const workbook = new ExcelJS.Workbook();
  const [sheet, old] = ['New', 'Old'].map(name => workbook.addWorksheet(name));
  for (let row = 1; row <= 60; row++) {
    sheet.getCell(row, 5).value = row;
    old.getCell(row, 3).value = row;
  }
  const formula = `Old!C${5 + distance}>1`;
  sheet.addConditionalFormatting({
    ref,
    rules: [
      {type: 'expression', formulae: [formula], style: {font: {bold: true}}},
      {type: 'colorScale', cfvo: [{type: 'min'}, {type: 'max'}], color: [{argb: 'FFFFFFFF'}, {argb: 'FF00FF00'}]},
    ],
  });
  sheet.dataValidations.add(`B5:B${LAST}`, {type: 'custom', formulae: [formula]});
  return {workbook, sheet, old};
};

describe('A rule about another sheet', () => {
  it('is right for all its cells after rows come and go in the two sheets', async () => {
    let seed = 7;
    const random = n => {
      seed = (seed * 48271) % 2147483647;
      return seed % n;
    };
    for (let round = 0; round < 40; round++) {
      const distance = [0, 0, -4, -1, 2, 9][random(6)];
      const {workbook, sheet, old} = make(distance);
      // the rows by the numbers that they had: undefined for a new one
      const rows = {New: [], Old: []};
      for (let row = 1; row <= 60; row++) Object.values(rows).forEach(list => list.push(row));
      const changes = [];
      for (let i = 0; i <= random(5); i++) {
        const target = random(2) ? sheet : old;
        const [start, removed, inserted] = [1 + random(35), random(3) ? 0 : 1 + random(3), random(3)];
        target.spliceRows(start, removed, ...Array.from({length: inserted}, () => ['x']));
        // rows with other values stay the same rows
        const kept = Math.min(removed, inserted);
        const fresh = Array.from({length: inserted - kept}, () => undefined);
        rows[target.name].splice(start - 1 + kept, removed - kept, ...fresh);
        changes.push([target.name, start, removed, inserted]);
      }
      const check = found => {
        let count = 0;
        rows.New.forEach((was, i) => {
          if (was === undefined || was < 5 || was > LAST) return;
          const at = rows.Old.indexOf(was + distance) + 1;
          const text = `${JSON.stringify(changes)} distance ${distance}, row ${i + 1}`;
          if (at) expect(found.get(i + 1), text).to.equal(`Old!C${at}>1`);
          else expect(found.get(i + 1), text).to.match(/#REF!>1/);
          count++;
        });
        // the new rows in the middle have the rule too
        const own = rows.New.map((was, i) => [was, i + 1]).filter(([was]) => was >= 5 && was <= LAST);
        const [[, first], [, last]] = [own[0], own[own.length - 1]];
        for (let row = first; row <= last; row++) expect(found.has(row), `${JSON.stringify(changes)}, row ${row}`).to.equal(true);
        expect(count).to.be.above(0);
      };
      check(formatsOf(sheet));
      check(await validationsOf(workbook));
      // the other rule looks at all its cells together
      const scales = sheet.conditionalFormattings.filter(({rules}) => rules.some(({type}) => type === 'colorScale'));
      expect(scales.length).to.equal(1);
    }
  });

  it('stays one if a formula is right for all', () => {
    [
      ({old}) => old.spliceRows(40, 1),
      ({old}) => old.insertRow(1, ['x']),
      ({sheet}) => sheet.insertRow(2, ['x']),
    ].forEach(change => {
      const all = make(0);
      change(all);
      expect(all.sheet.conditionalFormattings.length).to.equal(1);
    });
    const {sheet, old} = make(0);
    sheet.conditionalFormattings = [{ref: 'A2:A20', rules: [{type: 'expression', formulae: ['Old!$C$9>C1'], style: {}}]}];
    old.insertRow(5, ['x']);
    sheet.insertRow(8, ['x']);
    expect(sheet.conditionalFormattings.map(({ref, rules}) => [ref, rules[0].formulae[0]])).to.deep.equal([
      ['A2:A21', 'Old!$C$10>C1'],
    ]);
  });

  it('can have many ranges, columns and formulas with a range', () => {
    const {sheet, old} = make(0);
    const formulae = ['SUM(Old!B2:D3)+Old!$A2'];
    old.getCell('J9').value = 1;
    sheet.conditionalFormattings = [{ref: 'B2:D9 F2:F9 H20:H21', rules: [{type: 'expression', formulae, style: {}}]}];
    old.insertRow(6, ['x']);
    const list = () => sheet.conditionalFormattings.map(({ref, rules}) => [ref, rules[0].formulae[0]]);
    expect(list()).to.deep.equal([
      ['B2:D4 F2:F4', 'SUM(Old!B2:D3)+Old!$A2'],
      ['B5:D5 F5:F5', 'SUM(Old!B5:D7)+Old!$A5'],
      ['B6:D9 F6:F9 H20:H21', 'SUM(Old!B7:D8)+Old!$A7'],
    ]);
    old.spliceColumns(4, 0, ['x']);
    expect(list().slice(0, 2)).to.deep.equal([
      ['B2:C4', 'SUM(Old!B2:E3)+Old!$A2'],
      ['D2:D4 F2:F4', 'SUM(Old!E2:G3)+Old!$A2'],
    ]);
  });

  it('gives a warning if it would need too many parts', () => {
    const workbook = new ExcelJS.Workbook();
    const [sheet, old] = ['New', 'Old'].map(name => workbook.addWorksheet(name));
    for (let row = 1; row <= 3000; row++) old.getCell(row, 1).value = row;
    sheet.addConditionalFormatting({ref: 'A1:A3000', rules: [{type: 'expression', formulae: ['Old!A1>1'], style: {}}]});
    sheet.dataValidations.add('B1:B3000', {type: 'custom', formulae: ['Old!A1>1']});
    for (let row = 1; row < 1200; row++) old.insertRow(row * 3, ['x']);
    expect(sheet.conditionalFormattings.length).to.equal(500);
    expect(Object.keys(sheet.dataValidations.model).length).to.equal(500);
    expect(workbook.warnings.map(({feature, worksheet, count}) => [feature, worksheet, count])).to.deep.equal([
      ['formulas', 'New', 1],
    ]);
  });
});
