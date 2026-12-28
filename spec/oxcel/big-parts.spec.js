// A part of a file can be longer than the longest string of Node, 512 MB. The engines read and write
// its texts in pieces. Here the longest string is short, so that the files are small
const fs = require('fs');
const os = require('os');
const path = require('path');
const {load, texts, patch, fileOf, SHEET, STRINGS} = require('./files');

const engines = verquire('engine');
const limits = verquire('engine/limits');

const MAX = 20000;
const {MAX: longest} = limits.strings;
const EXCEPT = 'The file has a part that is too big for a string';

// all with a value of its own, some without characters, with entities, or with 4 bytes in UTF-8
const textOf = i => (i % 50 === 7 ? '' : `text ${i} ${['&', 'é', '😀', '<b>', ' x '][i % 5]}`);
const rows = 1500;
const file = (edit, options) =>
  fileOf(ws => {
    for (let i = 1; i <= rows; i++) {
      ws.addRow([textOf(i), i, {formula: `"${textOf(i).replace(/"/g, '')}"&A${i}`, result: textOf(i)}, i % 100 ? null : {richText: [{text: `r${i}`}]}]);
    }
    if (edit) edit(ws);
  }, options);
const valuesOf = workbook => workbook.worksheets[0].getSheetValues();

describe('a part that is too long for a string', () => {
  afterEach(() => {
    limits.strings.MAX = longest;
  });

  for (const options of [{}, {useSharedStrings: false}]) {
    it(`is read and written: ${JSON.stringify(options)}`, async () => {
      const buffer = await file(undefined, options);
      const expected = valuesOf(await load(buffer));
      expect(expected[8][3].result).to.equal(textOf(8));
      expect(expected[3][1]).to.equal(textOf(3));

      limits.strings.MAX = MAX;
      const workbook = await load(buffer);
      expect(valuesOf(workbook)).to.deep.equal(expected);
      const again = await workbook.xlsx.writeBuffer(options);
      const written = await file(undefined, options);
      limits.strings.MAX = longest;
      const [before, after] = [await texts(buffer), await texts(written)];
      for (const part of [SHEET, STRINGS]) expect(after[part] === before[part], part).to.equal(true);
      expect(valuesOf(await load(again))).to.deep.equal(expected);
    });
  }

  if (!engines.engine) return;

  const errorOf = promise => promise.then(() => undefined, error => error);

  it('has an error for one text that is too long', async () => {
    const long = 'x'.repeat(MAX + 1);
    const inline = await patch(await file(), {[SHEET]: xml => xml.replace(/<row r="2"[^]*?<\/row>/, `<row r="2"><c r="A2" t="str"><f>A1</f><v>${long}</v></c></row>`)});
    const tail = await patch(await file(), {[SHEET]: xml => xml.replace('</sheetData>', `</sheetData><!--${long}-->`)});
    limits.strings.MAX = MAX;
    if (engines.engine.name === 'rust') expect(await errorOf(load(inline))).to.include({message: EXCEPT, code: 'OXCEL_MEMORY'});
    expect(await errorOf(load(tail))).to.include({message: EXCEPT, code: 'OXCEL_MEMORY'});
  });

  it('counts for the limit of the memory', async () => {
    const {OXCEL_MAX_UNPACKED_MB: before} = process.env;
    const big = await patch(await file(), {[STRINGS]: xml => xml.replace('</sst>', `${' '.repeat(2e6)}</sst>`)});
    limits.strings.MAX = MAX;
    process.env.OXCEL_MAX_UNPACKED_MB = '1';
    try {
      expect((await errorOf(load(big))).message).to.match(/and the limit is 1 MB\. OXCEL_MAX_UNPACKED_MB changes the limit$/);
    } finally {
      if (before === undefined) delete process.env.OXCEL_MAX_UNPACKED_MB;
      else process.env.OXCEL_MAX_UNPACKED_MB = before;
    }
  });

  if (engines.engine.name === 'rust') {
    it('needs no new binary for the other files', async () => {
      // what a binary of an older version knows
      const binary = path.join(os.tmpdir(), `oxcel-older-${process.pid}.js`);
      fs.writeFileSync(
        binary,
        `exports.read = async () => [{name: 'a', strings: {text: 'onetwo', ends: [3, 6]}, xml: []}];
         exports.write = async parts => parts;`
      );
      const {OXCEL_BINARY: before} = process.env;
      process.env.OXCEL_BINARY = binary;
      try {
        const older = verquire('engine/native')();
        const [{strings}] = await older.read(Buffer.alloc(0), {});
        expect([strings.get(0), strings.get(1)]).to.deep.equal(['one', 'two']);
        // it would leave out all but the first piece
        expect(older.joinPieces).to.equal(undefined);
        const list = ['one', 'two'];
        const [part] = await older.write([{name: 'a', data: {strings: {count: 2, list, rich: new Map()}}}], 1);
        expect(part.strings.list).to.deep.equal({text: 'one two ', lengths: new Uint32Array([3, 3])});
      } finally {
        if (before === undefined) delete process.env.OXCEL_BINARY;
        else process.env.OXCEL_BINARY = before;
        fs.unlinkSync(binary);
      }
    });
  }

  if (engines.engine.name !== 'js') return;

  it('has its shared strings cut in pieces', async () => {
    const {read, readStrings} = verquire('engine/js-read');
    const buffer = await file();
    const partOf = entries => entries.find(({name}) => name === STRINGS);
    const whole = partOf(await read(buffer, {}));
    for (const piece of [1, 100, 5000]) {
      const cut = partOf(await read(buffer, {piece}));
      expect(cut).to.deep.equal(whole);
    }
    expect(readStrings('<sst></sst>').strings.length).to.equal(0);
    const gap = await patch(buffer, {[STRINGS]: xml => xml.replace('</si><si>', '</si>x<si>')});
    expect((await errorOf(read(gap, {piece: 1}))).message).to.equal('text between the tags');
  });
});
