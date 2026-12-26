// Text of a file or of a user must not change the prototype of all the objects of the program.
const {load, patch, fileOf, SHEET, BOOK} = require('./edit-xml');

const ExcelJS = verquire('exceljs');
const _ = verquire('utils/under-dash');

const names = () => Object.getOwnPropertyNames(Object.prototype).concat(Object.getOwnPropertyNames(Object));

describe('names like __proto__', () => {
  // an `it` that also looks at the prototype before and after
  const check = (title, work) =>
    it(title, async () => {
      const before = names();
      let added;
      try {
        await work();
      } finally {
        added = names().filter(name => !before.includes(name));
        added.forEach(name => {
          delete Object.prototype[name];
          delete Object[name];
        });
      }
      expect(added).to.deep.equal([]);
    });

  check('do no harm in a note', async () => {
    const wb = new ExcelJS.Workbook();
    const cell = wb.addWorksheet('S').getCell('A1');
    cell.note = JSON.parse('{"texts": [{"text": "x"}], "__proto__": {"polluted": 1}, "margins": {"__proto__": {"polluted": 1}}}');
    expect(cell.model.comment.note.texts).to.deep.equal([{text: 'x'}]);
    await wb.xlsx.writeBuffer();
  });

  check('do no harm in deepMerge', () => {
    const merged = _.deepMerge({}, JSON.parse('{"a": {"b": 1}, "__proto__": {"polluted": 1}, "constructor": {"prototype": {"polluted": 1}}}'));
    expect(merged.a).to.deep.equal({b: 1});
    // a value that is only called like something of the prototype stays
    expect(_.deepMerge({}, {toString: {x: 1}}).toString).to.deep.equal({x: 1});
  });

  check('do no harm as the id of a conditional format in a file', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.addRow([1]);
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [{type: 'dataBar', gradient: false, cfvo: [{type: 'min'}, {type: 'max'}], color: {argb: 'FFFF0000'}}],
    });
    for (const id of ['__proto__', 'constructor', 'toString']) {
      const buffer = await patch(await wb.xlsx.writeBuffer(), {
        [SHEET]: xml => xml.replace(/(<x14:cfRule [^>]*id=")[^"]*/, `$1${id}`).replace(/<x14:id>[^<]*<\/x14:id>/, ''),
      });
      await load(buffer);
    }
  });

  check('do no harm as the name of a sheet in a defined name', async () => {
    const buffer = await patch(await fileOf([[1]]), {
      [BOOK]: xml =>
        xml.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="one">__proto__!$A$1</definedName>' +
            '<definedName name="__proto__">S!$A$1</definedName><definedName name="toString">S!$B$1</definedName></definedNames>'
        ),
    });
    const wb = await load(buffer);
    expect(wb.definedNames.getRanges('one').ranges).to.have.length(1);
    expect(wb.worksheets[0].getCell('A1').names).to.deep.equal(['__proto__']);
    expect(wb.worksheets[0].getCell('B1').names).to.deep.equal(['toString']);
    expect(wb.worksheets[0].getCell('C1').names).to.deep.equal([]);
    wb.worksheets[0].getCell('D1').name = 'constructor';
    const copy = await load(await wb.xlsx.writeBuffer());
    expect(copy.definedNames.model.map(({name}) => name).sort()).to.deep.equal(['__proto__', 'constructor', 'one', 'toString']);
  });

  check('are keys of columns like any other', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    ws.columns = [{key: 'constructor'}, {key: '__proto__'}];
    ws.addRow(JSON.parse('{"constructor": "a", "__proto__": "b"}'));
    expect(ws.getRow(1).values).to.deep.equal([, 'a', 'b']); // eslint-disable-line no-sparse-arrays
    expect(ws.getColumn('constructor').number).to.equal(1);
    expect(() => ws.getColumn('toString')).to.throw('Out of bounds');
  });
});
