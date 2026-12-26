// What the streaming writer got wrong in ExcelJS too.
const {PassThrough} = require('stream');
const {parts, ORDER} = require('./oracle');
const {random} = require('./random-sheet');

const ExcelJS = verquire('exceljs');
const {slideFormula} = verquire('utils/shared-formula');

const SHEET = 'xl/worksheets/sheet1.xml';

// `work` fills a workbook. Gives its files as text, and `book`: the file, read again
const write = async (work, options) => {
  const chunks = [];
  const stream = new PassThrough();
  stream.on('data', chunk => chunks.push(chunk));
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({stream, ...options});
  await work(wb);
  await wb.commit();
  const buffer = Buffer.concat(chunks);
  const files = await parts(buffer);
  Object.keys(files).forEach(name => {
    files[name] = files[name].toString();
  });
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(buffer);
  return {files, book};
};

describe('streaming writer, corrections', () => {
  describe('a sheet that is committed', () => {
    [
      ['addRow', ws => ws.addRow([2])],
      ['addRows', ws => ws.addRows([[2]])],
      ['getRow', ws => ws.getRow(5)],
      ['getCell', ws => ws.getCell('A5')],
      ['lastRow', ws => ws.lastRow],
      ['eachRow', ws => ws.eachRow(() => {})],
    ].forEach(([name, call]) => {
      it(`${name} says so`, async () => {
        const {book} = await write(wb => {
          const ws = wb.addWorksheet('Sales');
          ws.addRow([1]).commit();
          ws.commit();
          expect(() => call(ws)).to.throw(/"Sales".*committed/);
        });
        expect(book.getWorksheet('Sales').rowCount).to.equal(1);
      });
    });
  });

  it('addRows adds many rows and gives them back', async () => {
    const {book} = await write(wb => {
      const ws = wb.addWorksheet('a');
      ws.columns = [{key: 'x'}, {key: 'y'}];
      const rows = ws.addRows([[1, 2], {x: 3, y: 4}]);
      expect(rows.map(row => row.number)).to.deep.equal([1, 2]);
      rows[1].getCell(1).value = 5;
      rows[1].commit();
      ws.addRows([[6]]);
    });
    expect(book.getWorksheet('a').getSheetValues().slice(1).map(row => row.slice(1))).to.deep.equal([[1, 2], [5, 4], [6]]);
  });

  describe('what is set after addWorksheet', () => {
    const views = [{state: 'frozen', xSplit: 1, ySplit: 2}];

    it('views', async () => {
      const {book} = await write(wb => {
        const ws = wb.addWorksheet('a');
        ws.addRow([1]);
        ws.views = views;
        expect(ws.views).to.equal(views);
        ws.addRow([2]).commit();
      });
      expect(book.getWorksheet('a').views[0]).to.include({state: 'frozen', xSplit: 1, ySplit: 2});
    });

    it('views of a sheet without rows', async () => {
      const {book, files} = await write(wb => {
        wb.addWorksheet('a').views = views;
      });
      expect(book.getWorksheet('a').views[0]).to.include({state: 'frozen', ySplit: 2});
      expect(files[SHEET].match(/<sheetViews>/g).length).to.equal(1);
    });

    it('properties and pageSetup', async () => {
      const {files} = await write(wb => {
        const ws = wb.addWorksheet('a');
        ws.properties.tabColor = {argb: 'FF00FF00'};
        ws.properties.defaultRowHeight = 30;
        ws.pageSetup.fitToPage = true;
        ws.addRow([1]).commit();
      });
      expect(files[SHEET]).to.include('<tabColor rgb="FF00FF00"/>');
      expect(files[SHEET]).to.include('defaultRowHeight="30"');
      expect(files[SHEET]).to.include('fitToPage="1"');
    });

    it('keeps the order of the files', async () => {
      const {files} = await write(wb => {
        const [a, b] = [wb.addWorksheet('a'), wb.addWorksheet('b')];
        b.addRow([1]).commit();
        a.addRow([1]).commit();
      });
      expect(Object.keys(files).filter(name => /sheet\d/.test(name))).to.deep.equal([SHEET, 'xl/worksheets/sheet2.xml']);
    });
  });

  it('calcProperties of the workbook', async () => {
    const {files} = await write(wb => {
      wb.calcProperties.fullCalcOnLoad = true;
      wb.addWorksheet('a');
    });
    expect(files['xl/workbook.xml']).to.match(/<calcPr [^>]*fullCalcOnLoad="1"/);
  });

  describe('rich text', () => {
    const rich = (a, b) => ({richText: [{font: {bold: true}, text: a}, {text: b}]});
    [true, false].forEach(useSharedStrings => {
      it(`is not the same in all the cells, ${useSharedStrings ? 'with' : 'without'} shared strings`, async () => {
        const again = rich('one', 'more');
        const {book, files} = await write(
          wb => {
            const ws = wb.addWorksheet('a');
            const values = [rich('Bold', ' regular'), rich('Just', ' another'), rich('Bold', ' regular'), '[object Object]'];
            values.forEach(value => ws.addRow([value]).commit());
            // the same object with another text
            ws.addRow([again]).commit();
            again.richText[0].text = 'changed';
            ws.addRow([again]).commit();
          },
          {useSharedStrings, useStyles: true}
        );
        const texts = [1, 2, 3, 4, 5, 6].map(i => book.getWorksheet('a').getCell(i, 1).text);
        expect(texts).to.deep.equal(['Bold regular', 'Just another', 'Bold regular', '[object Object]', 'onemore', 'changedmore']);
        expect(book.getWorksheet('a').getCell('A2').value).to.deep.equal(rich('Just', ' another'));
        if (useSharedStrings) expect(files['xl/sharedStrings.xml'].match(/<si>/g).length).to.equal(5);
      });
    });
  });

  describe('shared formulas', () => {
    // {address: formula} of all the cells, as a program that opens the file sees them
    const formulas = book => {
      const all = {};
      book.worksheets[0].eachRow(row =>
        row.eachCell(cell => {
          if (cell.formula) all[cell.address] = cell.formula;
        })
      );
      return all;
    };
    const shares = xml => (xml.match(/<f [^>]*>/g) || []).map(tag => tag.replace(/<f |\/?>/g, ''));

    it('from the documentation', async () => {
      const {book, files} = await write(wb => {
        const ws = wb.addWorksheet('a');
        ws.getCell('B1').value = {formula: 'A1*2'};
        for (let i = 2; i <= 4; i++) ws.getCell(`B${i}`).value = {sharedFormula: 'B1', result: i};
        expect(ws.getCell('B3').formula).to.equal('A3*2');
      });
      expect(formulas(book)).to.deep.equal({B1: 'A1*2', B2: 'A2*2', B3: 'A3*2', B4: 'A4*2'});
      expect(book.worksheets[0].getCell('B3').result).to.equal(3);
      // no clone without a master
      expect(shares(files[SHEET])).to.deep.equal([]);
    });

    it('with rows that are gone, and with a style', async () => {
      const {book} = await write(
        wb => {
          const ws = wb.addWorksheet('a');
          const row = ws.addRow([1, {formula: 'A1+$A$1', result: 2}, {formula: 'B1&"x"', result: '2x'}]);
          row.getCell(3).font = {bold: true};
          row.commit();
          for (let i = 2; i < 6000; i++) ws.addRow([i, {sharedFormula: 'B1', result: i + 1}, {sharedFormula: 'C1'}]).commit();
        },
        {useStyles: true}
      );
      const all = formulas(book);
      expect([all.B2, all.C2, all.B5999, all.C5999]).to.deep.equal(['A2+$A$1', 'B2&"x"', 'A5999+$A$1', 'B5999&"x"']);
    });

    it('with a range the clones stay small, and each range has a number of its own', async () => {
      const {book, files} = await write(wb => {
        const ws = wb.addWorksheet('a');
        ws.addRow([1, {formula: 'A1*2', shareType: 'shared', ref: 'B1:B2'}]).commit();
        ws.addRow([1, {sharedFormula: 'B1'}, {formula: 'A2*3', shareType: 'shared', ref: 'C2:C3'}]).commit();
        // B3 is out of the range of B1
        ws.addRow([1, {sharedFormula: 'B1'}, {sharedFormula: 'C2'}]).commit();
      });
      expect(formulas(book)).to.deep.equal({B1: 'A1*2', B2: 'A2*2', C2: 'A2*3', B3: 'A3*2', C3: 'A3*3'});
      expect(shares(files[SHEET])).to.deep.equal([
        't="shared" ref="B1:B2" si="0"',
        't="shared" si="0"',
        't="shared" ref="C2:C3" si="1"',
        't="shared" si="1"',
      ]);
    });

    it('in one row', async () => {
      const {book} = await write(wb => {
        const ws = wb.addWorksheet('a');
        ws.addRow([1, 2, 3]).commit();
        ws.addRow([{formula: 'A1*2'}, {sharedFormula: 'A2'}, {sharedFormula: 'A2'}]).commit();
        ws.addRow([{sharedFormula: 'A2'}, {sharedFormula: 'A2'}]).commit();
      });
      expect(formulas(book)).to.deep.equal({A2: 'A1*2', B2: 'B1*2', C2: 'C1*2', A3: 'A2*2', B3: 'B2*2'});
    });

    it('that goes out of the sheet', async () => {
      const {book} = await write(wb => {
        const ws = wb.addWorksheet('a');
        ws.addRow([]);
        ws.addRow([1, {formula: 'A1+$A2+A$1'}]).commit();
        ws.addRow([{sharedFormula: 'B2'}]).commit();
      });
      expect(formulas(book)).to.deep.equal({B2: 'A1+$A2+A$1', A3: '#REF!+$A3+#REF!'});
    });

    it('takes no time for a formula made to be slow', () => {
      const start = Date.now();
      ['-', 'A-', 'A1', '$', 'a!', '[', '[a', '"\'', '(', 'A:', 'A:A', '1:', '1:1', ':', '$A:$'].forEach(part => slideFormula(part.repeat(100000 / part.length), 'A1', 'B2'));
      expect(Date.now() - start).to.be.below(1000);
    });

    it('changes only the cells', () => {
      const slide = formula => slideFormula(formula, 'B2', 'C3');
      expect(slide('ab1!A1+LOG10(A1)+B1-LOG10(2)')).to.equal('ab1!B2+LOG10(B2)+C2-LOG10(2)');
      expect(slide('A1-Plan1!A1+C$3-Plan1!$A1')).to.equal('B2-Plan1!B2+D$3-Plan1!$A2');
      expect(slide("'Q1 2024'!A1+'It''s A1'!A1")).to.equal("'Q1 2024'!B2+'It''s A1'!B2");
      expect(slide('IF(A1="A1","see B2",Tab[Col1]+[1]Plan1!A1)')).to.equal('IF(B2="A1","see B2",Tab[Col1]+[1]Plan1!B2)');
      expect(slide('ABCD1+total.A1+ação1+1E5+A1:B$2')).to.equal('ABCD1+total.A1+ação1+1E5+B2:C$2');
      expect(slideFormula('Plan1!A1', 'B2', 'A1')).to.equal('Plan1!#REF!');
    });

    it('moves whole columns and rows', () => {
      const slide = (formula, to) => slideFormula(formula, 'B2', to);
      expect(slide('VLOOKUP(A2,Plan2!B:C,2,0)', 'C2')).to.equal('VLOOKUP(B2,Plan2!C:D,2,0)');
      expect(slide('SUM(A:A)+SUM(1:1)', 'C2')).to.equal('SUM(B:B)+SUM(1:1)');
      expect(slide('SUM(A:A)+SUM(1:1)', 'B3')).to.equal('SUM(A:A)+SUM(2:2)');
      expect(slide('$A:B+$A:$B+A:$B+$1:2+$1:$2+1:$2', 'C3')).to.equal('$A:C+$A:$B+B:$B+$1:3+$1:$2+2:$2');
      expect(slide("'a:b'!C:C+\"D:D\"+T[E:E]+a1:INDEX(B:B,3)", 'C3')).to.equal("'a:b'!D:D+\"D:D\"+T[E:E]+B2:INDEX(C:C,3)");
      // sheets from one to another, names, and what is no range
      const others = 'Jan:Mar!$A$1+a:b!$A$1+total:x+ABCD:ABCE+XFE:XFE+x.A:$B$1+0:0+1:1048577+é:é+A:$1';
      expect(slide(others, 'C3')).to.equal(others);
      expect(slide('Plan1!A:B+1:2', 'A1')).to.equal('Plan1!#REF!+#REF!');
      expect(slide('XFC:XFD', 'C2')).to.equal('#REF!');
      expect(slide('1048575:1048576', 'B3')).to.equal('#REF!');
    });

    it('random ones', async () => {
      const letter = c => 'ABCDEFGH'[c - 1];
      for (let seed = 1; seed <= 20; seed++) {
        const r = random(seed);
        const int = max => Math.floor(r() * max);
        const expected = {};
        const {book, files} = await write(wb => {
          const ws = wb.addWorksheet('a');
          const masters = [];
          for (let i = 2; i < 40; i++) {
            const row = ws.getRow(i);
            for (let c = 1; c <= 8; c++) {
              const address = `${letter(c)}${i}`;
              const master = masters[int(masters.length)];
              if (r() < 0.2) {
                const formula = `A1+${letter(c)}${i - 1}*$B$1`;
                const last = `${letter(c + int(9 - c))}${i + int(4)}`;
                row.getCell(c).value = r() < 0.5 ? {formula} : {formula, shareType: 'shared', ref: `${address}:${last}`};
                masters.push(address);
                expected[address] = formula;
              } else if (master && r() < 0.6) {
                row.getCell(c).value = {sharedFormula: master, result: i};
                expected[address] = slideFormula(expected[master], master, address);
              }
            }
            row.commit();
          }
        });
        expect(formulas(book), `seed ${seed}`).to.deep.equal(expected);
        const numbers = shares(files[SHEET]).filter(share => share.includes('ref=')).map(share => /si="\d+"/.exec(share)[0]);
        expect(new Set(numbers).size).to.equal(numbers.length);
      }
    });

    it('without a master is still an error', async () => {
      await write(wb => {
        const row = wb.addWorksheet('a').addRow([{sharedFormula: 'C9'}]);
        expect(() => row.commit()).to.throw(/master must exist/);
      });
    });
  });

  describe('conditional formats that live in the extensions', () => {
    const cfvo = [{type: 'percent', value: 0}, {type: 'percent', value: 33}, {type: 'percent', value: 67}];
    const icons = [{iconSet: '5Arrows', iconId: 4}, {iconSet: '3TrafficLights1', iconId: 0}, {iconSet: '3Symbols2', iconId: 2}];
    const rules = {
      'mixed icons': {type: 'iconSet', priority: 1, custom: true, cfvo, icons},
      '3Triangles': {type: 'iconSet', priority: 1, iconSet: '3Triangles', cfvo},
      'a bar without gradient': {type: 'dataBar', priority: 1, gradient: false, cfvo: [{type: 'min'}, {type: 'max'}], color: {argb: 'FFFF0000'}},
    };
    const ids = xml => xml.replace(/\{[0-9A-F-]{36}\}/gi, '{id}');

    Object.keys(rules).forEach(name => {
      it(`${name}, as in a workbook`, async () => {
        const fill = wb => {
          const ws = wb.addWorksheet('a');
          ws.addRow([1]);
          ws.addConditionalFormatting({ref: 'A1:A3', rules: [JSON.parse(JSON.stringify(rules[name]))]});
          return ws;
        };
        const {files} = await write(wb => {
          fill(wb).addBackgroundImage(wb.addImage({buffer: Buffer.from('x'), extension: 'png'}));
        });
        const other = new ExcelJS.Workbook();
        fill(other);
        const expected = (await parts(await other.xlsx.writeBuffer()))[SHEET].toString();
        const pick = xml => ids(xml).match(/<conditionalFormatting.*<\/conditionalFormatting>|<extLst><ext .*<\/extLst>/g);
        expect(pick(files[SHEET]).join('\n')).to.include('x14:cfRule');
        expect(pick(files[SHEET])).to.deep.equal(pick(expected));
        const tags = files[SHEET].replace(/<sheetData>.*<\/sheetData>/, '').match(/<(conditionalFormatting|picture|pageMargins|extLst>)/g);
        const places = tags.map(tag => ORDER.indexOf(/\w+/.exec(tag)[0])).filter((at, i, all) => at !== all[i - 1]);
        expect(places.slice(0, 1).concat(places.slice(-2))).to.deep.equal([...places.slice(0, 1).concat(places.slice(-2))].sort((a, b) => a - b));
      });
    });
  });
});

describe('Workbook, useSharedStrings', () => {
  const fill = () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('a');
    ws.addRow(['text', 1, {richText: [{font: {bold: true}, text: 'rich'}]}, {text: 'link', hyperlink: 'http://example.com'}, ' <&> ']);
    return wb;
  };
  const files = async options => {
    const buffer = await fill().xlsx.writeBuffer(options);
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(buffer);
    return {names: await parts(buffer), values: book.worksheets[0].getRow(1).values};
  };

  it('false puts the texts in the sheet', async () => {
    const [shared, own] = [await files({}), await files({useSharedStrings: false})];
    expect(shared.names).to.have.property('xl/sharedStrings.xml');
    expect(own.names).not.to.have.property('xl/sharedStrings.xml');
    expect(own.names['[Content_Types].xml'].toString()).not.to.include('sharedStrings');
    expect(own.names['xl/_rels/workbook.xml.rels'].toString()).not.to.include('sharedStrings');
    expect(own.names[SHEET].toString()).not.to.include('t="s"');
    expect(own.values).to.deep.equal(shared.values);
  });
});
