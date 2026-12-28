// Values that a file cannot have, or that changed on their way to a file and back.
const {check} = require('./package');
const {load, texts, patch, fileOf, fileWith, stream, streamOut, SHEET, STRINGS} = require('./files');

const cellOf = (xml, address) => new RegExp(`<c r="${address}".*?(?:</c>|/>)`).exec(xml)[0];

describe('values', () => {
  describe('that are not a number', () => {
    const BAD = {NaN, Infinity, '-Infinity': -Infinity, 'an invalid date': new Date('x')};

    Object.keys(BAD).forEach(name => {
      const value = BAD[name];
      const fill = ws => {
        ws.getCell('A1').value = value;
        ws.getCell('B1').value = 'text';
        ws.getCell('C1').value = {formula: 'A1', result: value};
        ws.getCell('D1').value = {formula: 'A1*2', result: value};
        ws.getCell('D1').note = 'not plain';
        ws.getCell('A1').font = {bold: true};
      };

      it(`${name} is an error in the cell, and the file is good`, async () => {
        for (const buffer of [await fileOf(fill), await streamOut(fill)]) {
          const xml = (await texts(buffer))[SHEET];
          expect(xml).not.to.match(/NaN|Infinity/);
          expect(cellOf(xml, 'A1')).to.match(/ t="e"><v>#NUM!<\/v>/);
          // without a result, Excel finds it
          expect(cellOf(xml, 'C1')).to.match(/<f>A1<\/f><\/c>/);
          const ws = (await load(buffer)).worksheets[0];
          expect(ws.getCell('A1').value).to.deep.equal({error: '#NUM!'});
          expect(ws.getCell('A1').font).to.deep.include({bold: true});
          expect(ws.getCell('B1').value).to.equal('text');
          expect(ws.getCell('C1').value).to.deep.equal({formula: 'A1'});
          expect(ws.getCell('D1').value).to.deep.equal({formula: 'A1*2'});
        }
      });
    });

    it('do not change the shared strings of the other cells', async () => {
      const buffer = await fileOf(ws => {
        for (let i = 0; i < 3000; i++) ws.addRow([`text ${i % 2000}`, i % 7 ? i : NaN, {formula: 'A1', result: NaN}]);
        ws.getCell('D1').value = {richText: [{text: 'rich'}]};
      });
      const ws = (await load(buffer)).worksheets[0];
      for (let i = 0; i < 3000; i++) expect(ws.getCell(i + 1, 1).value).to.equal(`text ${i % 2000}`);
      expect(ws.getCell('D1').value).to.deep.equal({richText: [{text: 'rich'}]});
    });
  });

  describe('of a formula in a cell with a date format', () => {
    const rows =
      '<row r="1"><c r="A1" s="1" t="str"><f>B1</f><v>27/08/2025 19:33:34</v></c><c r="B1" s="1" t="b"><f>1=1</f><v>1</v></c>' +
      '<c r="C1" s="1" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="D1" s="1"><f>E1</f><v>45000</v></c></row>';
    const dated = ws => {
      ws.getCell('A1').value = new Date();
    };

    it('stay a text, a boolean or an error, and only a number is a date', async () => {
      const buffer = await fileWith(rows, {}, dated);
      const ws = (await load(buffer)).worksheets[0];
      const results = 'ABCD'.split('').map(col => ws.getCell(`${col}1`).result);
      expect(results).to.deep.equal(['27/08/2025 19:33:34', true, {error: '#DIV/0!'}, new Date('2023-03-15')]);
      const again = (await load(await ws.workbook.xlsx.writeBuffer())).worksheets[0];
      expect('ABCD'.split('').map(col => again.getCell(`${col}1`).result)).to.deep.equal(results);
    });

    it('is the same with a note or a link in the row', async () => {
      const buffer = await fileWith(rows, {}, (ws, wb) => {
        dated(ws, wb);
        ws.getCell('A1').note = 'n';
      });
      const ws = (await load(buffer)).worksheets[0];
      expect(ws.getCell('A1').result).to.equal('27/08/2025 19:33:34');
      expect(ws.getCell('B1').result).to.equal(true);
      expect(ws.getCell('D1').result).to.deep.equal(new Date('2023-03-15'));
    });
  });

  describe('that look like an escape of the format', () => {
    const LIST = ['CODE_x0041_1', '_x000D_', '_x000d_', '_x005F_x0041_', '__x0041__', '_x0041_x0042_', '_x00zz_', '_x41_', ' _x0041_ ', '_', 'x_x'];
    const fill = ws => {
      LIST.forEach(text => ws.addRow([text, {richText: [{text}, {font: {bold: true}, text}]}]));
      ws.getCell('C1').value = {text: LIST[0], hyperlink: 'http://a'};
    };
    const checkAll = value => {
      LIST.forEach((text, i) => {
        const [a, b] = value(i + 1);
        expect(a).to.equal(text);
        expect(b.richText.map(run => run.text)).to.deep.equal([text, text]);
      });
    };

    it('come back as they were', async () => {
      const buffer = await fileOf(fill);
      const ws = (await load(buffer)).worksheets[0];
      checkAll(row => [ws.getCell(row, 1).value, ws.getCell(row, 2).value]);
      expect(ws.getCell('C1').value.text).to.equal(LIST[0]);
      const [rows] = await stream(buffer);
      checkAll(row => [rows[row - 1].getCell(1).value, rows[row - 1].getCell(2).value]);
      const streamed = (await load(await streamOut(fill))).worksheets[0];
      LIST.forEach((text, i) => expect(streamed.getCell(i + 1, 1).value).to.equal(text));
    });

    it('have the escape that Excel writes', async () => {
      const all = await texts(await fileOf(ws => ws.addRow(['CODE_x0041_1', 'a_b'])));
      expect(all[STRINGS]).to.include('<t>CODE_x005F_x0041_1</t>').and.to.include('<t>a_b</t>');
    });

    it('come back from a file without shared strings too', async () => {
      const buffer = await streamOut(fill, {useSharedStrings: false});
      const ws = (await load(buffer)).worksheets[0];
      LIST.forEach((text, i) => expect(ws.getCell(i + 1, 1).value).to.equal(text));
    });

    it('take no time in a long text', async () => {
      const text = '_x00'.repeat(1e5);
      const start = Date.now();
      const ws = (await load(await fileOf(sheet => sheet.addRow([text, '_'.repeat(4e5)])))).worksheets[0];
      expect(ws.getCell('A1').value).to.equal(text);
      expect(Date.now() - start).to.be.below(1500);
    });

    it('are the same in a formula, in its result and in a text without shared strings', async () => {
      const add = ws => LIST.forEach(text => ws.addRow([{formula: `"${text}"`, result: text}, text]));
      const compare = async buffer => {
        const ws = (await load(buffer)).worksheets[0];
        const [rows] = await stream(buffer);
        LIST.forEach((text, i) => {
          for (const row of [ws.getRow(i + 1), rows[i]]) {
            expect([row.getCell(1).formula, row.getCell(1).result]).to.deep.equal([`"${text}"`, text]);
            expect(row.getCell(2).value).to.equal(text);
          }
        });
      };
      const buffer = await fileOf(add);
      expect((await texts(buffer))[SHEET]).to.include('<f>"CODE_x005F_x0041_1"</f><v>CODE_x005F_x0041_1</v>'.replace(/"/g, '&quot;'));
      await compare(buffer);
      await compare(await streamOut(add));
    });

    it('are read in the text of a cell, with small letters too', async () => {
      const cells = ['t="inlineStr"><is><t>a_x000d_b</t></is>', 't="str"><v>a_x000D_b</v>', 't="str"><f>"a_x000d_b"</f><v>a_x000D_b</v>'];
      const row = cells.map((cell, i) => `<c r="${'ABC'[i]}1" ${cell}</c>`).join('');
      const buffer = await patch(await fileOf(ws => ws.addRow([1])), {
        [SHEET]: xml => xml.replace(/<c .*<\/c>/, () => row),
      });
      for (const one of [(await load(buffer)).worksheets[0].getRow(1), (await stream(buffer))[0][0]]) {
        expect([1, 2, 3].map(col => one.getCell(col).text)).to.deep.equal(['a\rb', 'a\rb', 'a\rb']);
        expect(one.getCell(3).formula).to.equal('"a\rb"');
      }
    });

    it('are read from a file of Excel in every reader', async () => {
      const buffer = await patch(await fileOf(ws => ws.addRow(['one'])), {
        [STRINGS]: xml => xml.replace('>one<', '>a_x000d_\nb_x005F_x0041__x000D_<'),
      });
      expect((await load(buffer)).worksheets[0].getCell('A1').value).to.equal('a\r\nb_x0041_\r');
      expect((await stream(buffer))[0][0].getCell(1).value).to.equal('a\r\nb_x0041_\r');
    });
  });

  describe('with characters that XML does not allow', () => {
    it('lose U+FFFE and U+FFFF, and nothing else', async () => {
      const text = 'a\uFFFEb\uFFFFc \uFFFD \uFEFF é \uF8FF < &';
      const good = 'abc \uFFFD \uFEFF é \uF8FF < &';
      const fill = ws => {
        ws.getCell('A1').value = text;
        ws.getCell('B1').value = {formula: 'A1', result: text};
        ws.getCell('C1').value = {richText: [{text}]};
        ws.getCell('D1').note = text;
      };
      for (const buffer of [await fileOf(fill), await streamOut(fill)]) {
        Object.entries(await texts(buffer)).forEach(([name, xml]) => expect(xml, name).not.to.match(/[\uFFFE\uFFFF]/));
        const ws = (await load(buffer)).worksheets[0];
        expect(ws.getCell('A1').value).to.equal(good);
        expect(ws.getCell('B1').result).to.equal(good);
        expect(ws.getCell('C1').value.richText[0].text).to.equal(good);
      }
    });
  });

  it('a file with all of them is whole', async () => {
    await check(await fileOf(ws => ws.addRow([NaN, '_x0041_', '\uFFFF', new Date('x')])));
  });
});
